using System.Globalization;
using System.Text;

namespace FreeSlate.Xlsx.Ods;

// A table as a worksheet part: its columns with their widths and formats, its rows with their heights and cells, its
// merged cells, array formulas, links and window.
sealed partial class OdsReader
{
    /// <summary>The longest text a cell holds.</summary>
    const int MaxText = 32767;

    /// <summary>The most cells of a sheet the engine looks at one by one (cells with something in them and those of merged ranges).</summary>
    const long MaxVisits = 200_000_000;

    /// <summary>What a sheet's columns are given: width in pixels, cell format, whether hidden, outline level.</summary>
    sealed class ColumnInfo
    {
        public readonly int[] Pixels = new int[Grid.Columns];
        public readonly int[] Format = new int[Grid.Columns];
        public readonly bool[] Hidden = new bool[Grid.Columns];
        public readonly byte[] Level = new byte[Grid.Columns];
        public readonly string?[] Style = new string?[Grid.Columns];

        /// <summary>The width of columns without one of their own (defaultColWidth) where the file's last columns give one; 0 for the standard.</summary>
        public int DefaultPixels;

        /// <summary>The columns as Excel writes them: first, last and the attributes after min and max.</summary>
        public readonly List<(int First, int Last, string Shape)> Written = [];

        /// <summary>The columns in runs of the same format: first, last, format.</summary>
        public readonly List<(int First, int Last, int Format)> Runs = [];

        /// <summary>Whether the columns themselves have these formats, not only the cells of the rows the table has.</summary>
        public bool Whole = true;
    }

    /// <summary>A merged range and the format Excel gives each of its cells.</summary>
    readonly record struct Merge(int Top, int Left, int Bottom, int Right, int Format);

    /// <summary>The most merged ranges a sheet may have.</summary>
    const int MaxMerges = 1_000_000;

    /// <summary>
    /// The merged ranges of a table, by their first rows: what spans from a cell (number-columns-spanned,
    /// number-rows-spanned). Excel gives every cell of the range the format of the first: that cell's own where it
    /// holds a value or text, else the default format with the first cell's borders and fill (measured: an empty
    /// first cell keeps neither its font nor its alignment, and the covered cells' own styles count for nothing).
    /// </summary>
    List<Merge> Merges(OdsSheet sheet, ColumnInfo columns)
    {
        var merges = new List<Merge>();
        foreach (var row in sheet.Rows)
        {
            foreach (var cell in row.Cells)
            {
                if (cell.Covered || cell.ColumnsSpanned <= 1 && cell.RowsSpanned <= 1 || cell.First >= Grid.Columns)
                    continue;
                var c = cell.First;
                var style = cell.Style ?? row.DefaultCellStyle ?? columns.Style[c];
                // In LibreOffice what is written into it later looks as its style says.
                var filled = cell.ValueType != null || cell.Formula != null || cell.Paragraphs is { Count: > 0 } || styles.ByOthers;
                var format = filled ? style != null ? formats.Of(style) : columns.Format[c] : formats.EmptyMerged(style);
                for (var repeat = 0; repeat < row.Count; repeat++)
                {
                    var r = row.First + repeat;
                    if (merges.Count >= MaxMerges)
                        throw new InvalidDataException("The sheet has more merged cells than the engine reads.");
                    merges.Add(new Merge(r, c, Math.Min(r + cell.RowsSpanned, Grid.Rows) - 1, Math.Min(c + cell.ColumnsSpanned, Grid.Columns) - 1, format));
                }
            }
        }
        sheet.Crossed = Editing.CrossedMerges.In([.. merges.Select(m => new RangeRef(m.Top, m.Left, m.Bottom, m.Right))]);
        return merges;
    }

    /// <summary>The fewest columns of a table whose rows are formatted as a whole by their last cells (up to IV, the last column sheets once had).</summary>
    const int FullWidth = 256;

    /// <summary>
    /// The fewest rows of a table whose columns are formatted as a whole by the style they name for their cells (measured: with 65,373 rows Excel gives the format to the column, with
    /// 32,003 to the cells of these rows).
    /// </summary>
    internal const int FullHeight = 65_000;

    /// <summary>More styled cells with nothing in them than this are kept as the format of their row or column, though that goes on beyond the table.</summary>
    const int ManyCells = 500_000;

    /// <summary>
    /// Whether styled cells with nothing in them at the end of a row are the row's format, which the cells beyond the table have as well: where they reach the column IV (measured: S1 to
    /// XFD1 of one style is the row's, and so is O1 to IV1 in a table of 256 columns, but nothing that ends before; LibreOffice writes only the columns it needs).
    /// </summary>
    /// <param name="cells">How many cells these are.</param>
    /// <param name="end">The column behind them.</param>
    /// <param name="width">How many columns the table has.</param>
    /// <param name="rows">How often the row stands there.</param>
    internal static bool Rowwide(int cells, int end, int width, int rows) => cells > 1 && end >= width && (end >= FullWidth || cells * (long)rows > ManyCells);

    byte[] Sheet(OdsSheet sheet, int index, bool active, OdsSettings settings, SheetLayout layout)
    {
        reading = sheet;
        var columns = Columns(sheet, layout);
        var (standard, follow) = UsualHeight(sheet, layout.RowHeight);
        // Where not all rows are as high as the default font needs, those that follow what they hold are not all alike.
        var plain = follow && Math.Abs(standard - layout.RowHeight) < 0.01;
        // The table's width: its columns, the whole grid where it gives none.
        var tableColumns = sheet.Columns.Count > 0 ? Math.Min(sheet.Columns[^1].First + sheet.Columns[^1].Count, Grid.Columns) : Grid.Columns;
        var data = new StringBuilder();
        var merged = Merges(sheet, columns);
        var open = new List<Merge>();
        var nextMerge = 0;
        var links = new List<(string Cell, string Target, string? Tip)>();
        matrices.Clear();
        var notes = new List<(int Row, int Column, OdsCell Cell)>();
        int firstRow = int.MaxValue, lastRow = -1, firstColumn = int.MaxValue, lastColumn = -1;
        var outlineRows = 0;
        var cellsWritten = 0L;
        var visited = 0L;
        // Empty rows hidden to the end of the grid (Excel writes them without any height) are those the sheet does not list where they are more than the others.
        var listed = sheet.Rows.Count;
        if (listed > 0 && sheet.Rows[^1].First + sheet.Rows[^1].Count >= Grid.Rows)
        {
            while (listed > 0 && sheet.Rows[listed - 1] is { Level: 0 } rest && (rest.Visibility == "collapse" || Flat(rest)) && !rest.Cells.Exists(c => c.HasContent || c.Covered))
                listed--;
        }
        var hides = listed < sheet.Rows.Count && sheet.Rows[listed].First < Grid.Rows / 2;
        // Where the columns themselves have no format, their cells are given what the column says of them.
        var clothing = !columns.Whole && columns.Runs.Exists(r => r.Format != 0);
        foreach (var row in hides ? sheet.Rows.Take(listed) : sheet.Rows)
        {
            if (row.Count == 0)
                continue;
            var (said, follows) = HeightOf(row, layout.RowHeight);
            // What such a row says of its height counts for those that are as the sheet has them.
            var usual = follows == follow && said == standard || follows && plain;
            var rowHidden = row.Visibility is "collapse" or "filter";
            var rowFormat = row.DefaultCellStyle != null ? formats.Of(row.DefaultCellStyle) : -1;
            var trailing = row.Cells.Count > 0 && row.Cells[^1] is { Covered: false, Style: not null, HasContent: false } last && Rowwide(last.Count, last.First + last.Count, tableColumns, row.Count) ? last : null;
            // The style Default as the row's is none for Excel: the columns' formats stay (measured: a row of Default to its end takes its columns'
            // styles, one of another style that looks like Default does not). For LibreOffice it is a style like others.
            if (trailing != null)
            {
                var trailingFormat = formats.Of(trailing.Style);
                if (rowFormat < 0)
                    rowFormat = trailing.Style == "Default" && !(styles.ByOthers && columns.Runs.Exists(r => r.Last >= trailing.First && r.Format != trailingFormat)) ? -1 : trailingFormat;
                else if (trailingFormat != rowFormat)
                    trailing = null;
            }
            // Where the row's format comes from styled cells to its end, cells without a style keep their columns' formats (measured).
            var rowFromTrailing = trailing != null && row.DefaultCellStyle == null && rowFormat >= 0;
            var level = Math.Min(row.Level, 7);
            // Rows repeated beyond the last one with anything in them are not written where they say nothing of their own.
            var plainRow = usual && !rowHidden && rowFormat < 0 && level == 0;
            var clothed = clothing && row.DefaultCellStyle == null;
            var hasCells = row.Cells.Any(c => c.HasContent || c.Style != null || c.Covered || clothed);
            if (plainRow && !hasCells && !hides)
                continue;
            // Rows repeated to the end of the grid with nothing in them are the sheet's rows beyond those used, but for hidden ones and those of another height (measured).
            if (row.First + row.Count >= Grid.Rows && row.Count > 1 && usual && !rowHidden && !row.Cells.Any(c => c.HasContent))
                continue;
            for (var repeat = 0; repeat < row.Count; repeat++)
            {
                var r = row.First + repeat;
                // The merged ranges this row is in, from the left.
                var changed = open.RemoveAll(m => m.Bottom < r) > 0;
                while (nextMerge < merged.Count && merged[nextMerge].Top <= r)
                {
                    if (merged[nextMerge].Bottom >= r)
                    {
                        open.Add(merged[nextMerge]);
                        changed = true;
                    }
                    nextMerge++;
                }
                if (changed)
                    open.Sort((a, b) => a.Left.CompareTo(b.Left));
                var inMerge = 0;
                var cells = new StringBuilder();
                var rowFirst = int.MaxValue;
                var rowLast = -1;
                foreach (var cell in row.Cells)
                {
                    if (ReferenceEquals(cell, trailing))
                        continue;
                    while (inMerge < open.Count && open[inMerge].Right < cell.First)
                        inMerge++;
                    var touched = inMerge < open.Count && open[inMerge].Left < cell.First + cell.Count;
                    if (cell.Style == null && !cell.HasContent && !touched && !rowFromTrailing && !clothed)
                        continue;
                    var style = cell.Style != null ? formats.Of(cell.Style) : -1;
                    var end = Math.Min(cell.First + cell.Count, Grid.Columns);
                    if (!cell.HasContent && !touched)
                    {
                        // Styled cells with nothing in them: written where their format is not the row's or column's, run by run of columns.
                        foreach (var (first, lastColumnOfRun, columnFormat) in columns.Runs)
                        {
                            if (lastColumnOfRun < cell.First)
                                continue;
                            if (first >= end)
                                break;
                            var own = style >= 0 ? style : columnFormat;
                            if (own == (rowFormat >= 0 ? rowFormat : columns.Whole ? columnFormat : 0))
                                continue;
                            for (var c = Math.Max(first, cell.First); c <= lastColumnOfRun && c < end; c++)
                            {
                                if (++cellsWritten > MaxCells)
                                    throw new InvalidDataException("The file has more cells than the engine reads.");
                                cells.Append("<c r=\"").Append(CellRef.ColumnName(c)).Append((r + 1).ToString(CultureInfo.InvariantCulture)).Append('"');
                                if (own != 0)
                                    cells.Append(" s=\"").Append(own.ToString(CultureInfo.InvariantCulture)).Append('"');
                                cells.Append("/>");
                                rowFirst = Math.Min(rowFirst, c);
                                rowLast = Math.Max(rowLast, c);
                            }
                        }
                        continue;
                    }
                    if ((visited += end - cell.First) > MaxVisits)
                        throw new InvalidDataException("The file has more cells than the engine reads.");
                    for (var c = cell.First; c < end; c++)
                    {
                        while (inMerge < open.Count && open[inMerge].Right < c)
                            inMerge++;
                        var inherited = rowFormat >= 0 ? rowFormat : columns.Whole ? columns.Format[c] : 0;
                        var format = inMerge < open.Count && open[inMerge].Left <= c ? open[inMerge].Format
                            : style >= 0 ? style : row.DefaultCellStyle != null ? rowFormat : columns.Format[c];
                        // Cells that others are joined over keep what they hold: their formulas count, and it is there again when they are taken apart (measured with LibreOffice; Excel writes nothing there).
                        if (cell.Annotation != null)
                            notes.Add((r, c, cell));
                        var content = Content(cell, r, c, cell.Style ?? row.DefaultCellStyle ?? columns.Style[c]);
                        if (content == null && format == inherited)
                            continue;
                        // A date, time or percentage in the general format takes Excel's format of its kind (measured: m/d/yyyy, h:mm AM/PM, 0.00%).
                        if (content != null && cell.ValueType is "date" or "time" or "percentage" && xlsx.General(format))
                        {
                            var (room, border) = (onPaper.Rooms.GetValueOrDefault(format, Printing.SaidRoom.Usual), onPaper.Borders.GetValueOrDefault(format));
                            format = xlsx.WithNumberFormat(format, cell.ValueType switch { "date" => "m/d/yyyy", "time" => "h:mm AM/PM", _ => "0.00%" });
                            onPaper.Keep(format, room, border);
                        }
                        if (++cellsWritten > MaxCells)
                            throw new InvalidDataException("The file has more cells than the engine reads.");
                        var reference = CellRef.ColumnName(c) + (r + 1).ToString(CultureInfo.InvariantCulture);
                        cells.Append("<c r=\"").Append(reference).Append('"');
                        if (format != 0)
                            cells.Append(" s=\"").Append(format.ToString(CultureInfo.InvariantCulture)).Append('"');
                        if (content != null)
                            cells.Append(content);
                        else
                            cells.Append("/>");
                        rowFirst = Math.Min(rowFirst, c);
                        rowLast = Math.Max(rowLast, c);
                        if (content != null)
                        {
                            firstColumn = Math.Min(firstColumn, c);
                            lastColumn = Math.Max(lastColumn, c);
                        }
                        if (cell.Paragraphs is { } paragraphs && paragraphs.TrueForAll(p => p.Linked || p.Runs.Count == 0) && paragraphs.SelectMany(p => p.Links).FirstOrDefault() is ({ } target, var tip))
                            links.Add((reference, target, tip));
                    }
                }
                if (cells.Length == 0 && plainRow && !hides)
                    continue;
                data.Append("<row r=\"").Append((r + 1).ToString(CultureInfo.InvariantCulture)).Append('"');
                if (rowFormat >= 0)
                    data.Append(" s=\"").Append(rowFormat.ToString(CultureInfo.InvariantCulture)).Append("\" customFormat=\"1\"");
                // Said also where all rows have it; rows that follow what they hold are given one only where they hold nothing: what the
                // default font needs, or for a format of the row's own what Excel or we found that its letters need. In files of other
                // programs these are fitted anew, as Excel does (measured: 18 points for letters of 14, whatever the file says).
                if (!follows)
                    data.Append(" ht=\"").Append(Number(said)).Append("\" customHeight=\"1\"");
                else if (cells.Length == 0 && !usual && (rowFormat < 0 || ByExcel || Ours))
                    data.Append(" ht=\"").Append(Number(rowFormat < 0 ? layout.RowHeight : said)).Append('"');
                else
                    sheet.Follows |= !follow;
                if (rowHidden)
                    data.Append(" hidden=\"1\"");
                if (level > 0)
                {
                    data.Append(" outlineLevel=\"").Append(level.ToString(CultureInfo.InvariantCulture)).Append('"');
                    outlineRows = Math.Max(outlineRows, level);
                }
                if (cells.Length == 0)
                    data.Append("/>");
                else
                    data.Append('>').Append(cells).Append("</row>");
                firstRow = Math.Min(firstRow, r);
                lastRow = Math.Max(lastRow, r);
                if (rowLast >= 0)
                {
                    firstColumn = Math.Min(firstColumn, rowFirst);
                    lastColumn = Math.Max(lastColumn, rowLast);
                }
                if (cellsWritten > MaxCells)
                    throw new InvalidDataException("The file has more cells than the engine reads.");
            }
        }
        // The rows the file does not give are as high as the default font needs, which is said where others are the usual ones (measured).
        for (var r = plain ? Grid.Rows : sheet.Rows[^1].First + sheet.Rows[^1].Count; r < Grid.Rows; r++)
            data.Append("<row r=\"").Append((r + 1).ToString(CultureInfo.InvariantCulture)).Append("\" ht=\"").Append(Number(layout.RowHeight)).Append("\"/>");

        var xml = new StringBuilder(XmlOut.Declaration)
            .Append($"<worksheet xmlns=\"{Main}\" xmlns:r=\"{RelationshipsNs}\">");
        if (sheet.TabColor != null)
            xml.Append("<sheetPr><tabColor rgb=\"").Append(sheet.TabColor).Append("\"/></sheetPr>");
        var dimension = lastRow < 0 || lastColumn < 0 ? "A1"
            : CellRef.ColumnName(firstColumn) + (firstRow + 1).ToString(CultureInfo.InvariantCulture)
              + (firstRow == lastRow && firstColumn == lastColumn ? "" : ":" + CellRef.ColumnName(lastColumn) + (lastRow + 1).ToString(CultureInfo.InvariantCulture));
        xml.Append("<dimension ref=\"").Append(dimension).Append("\"/>");
        View(xml, sheet, active, settings);
        // Columns are 10 characters wide where the file does not say otherwise; rows as high as the last ones the file gives.
        xml.Append("<sheetFormatPr baseColWidth=\"10\"");
        if (columns.DefaultPixels > 0)
            xml.Append(" defaultColWidth=\"").Append(Number(Width(columns.DefaultPixels, layout.Digit))).Append('"');
        xml.Append(" defaultRowHeight=\"").Append(Number(standard)).Append('"');
        // Said with 0 as well: that is how the engine knows that rows without cells are as high as this (see Fitting).
        if (!plain)
            xml.Append(follow ? " customHeight=\"0\"" : " customHeight=\"1\"");
        if (hides)
            xml.Append(" zeroHeight=\"1\"");
        if (outlineRows > 0)
            xml.Append(" outlineLevelRow=\"").Append(outlineRows.ToString(CultureInfo.InvariantCulture)).Append('"');
        var outlineColumns = columns.Level.Max();
        if (outlineColumns > 0)
            xml.Append(" outlineLevelCol=\"").Append(outlineColumns.ToString(CultureInfo.InvariantCulture)).Append('"');
        xml.Append("/>");
        Cols(xml, columns);
        xml.Append("<sheetData>").Append(data).Append("</sheetData>");
        if (merged.Count > 0)
        {
            xml.Append("<mergeCells count=\"").Append(merged.Count.ToString(CultureInfo.InvariantCulture)).Append("\">");
            foreach (var merge in merged)
            {
                xml.Append("<mergeCell ref=\"").Append(CellRef.ColumnName(merge.Left)).Append((merge.Top + 1).ToString(CultureInfo.InvariantCulture))
                    .Append(':').Append(CellRef.ColumnName(merge.Right)).Append((merge.Bottom + 1).ToString(CultureInfo.InvariantCulture)).Append("\"/>");
            }
            xml.Append("</mergeCells>");
        }
        var relationships = new List<(string Id, string Type, string Target, bool External)>();
        if (links.Count > 0)
        {
            xml.Append("<hyperlinks>");
            foreach (var (cell, target, tip) in links)
            {
                xml.Append("<hyperlink ref=\"").Append(cell).Append('"');
                // A place in the workbook, or one in another file by the names of its sheets.
                var mark = target.IndexOf('#');
                var place = mark < 0 ? null : target[(mark + 1)..];
                var address = mark < 0 ? target : target[..mark];
                if (address.Length > 0)
                {
                    // From within the file one step up is the folder the file is in.
                    if (address.StartsWith("../", StringComparison.Ordinal))
                        address = address[3..];
                    // The part of a page a web address names is a place as well, but none of a sheet.
                    if (place != null && (!address.Contains("://", StringComparison.Ordinal) || address.StartsWith("file:", StringComparison.OrdinalIgnoreCase)))
                        place = OdsReferences.ToExcel(place) ?? place;
                    var id = "rId" + (relationships.Count + 1).ToString(CultureInfo.InvariantCulture);
                    relationships.Add((id, RelationshipsNs + "/hyperlink", address, true));
                    xml.Append(" r:id=\"").Append(id).Append('"');
                }
                else if (place != null)
                    place = OdsReferences.ToExcel(place, renamed) ?? place;
                if (place != null)
                    xml.Append(" location=\"").Append(XmlOut.Escape(Openable.Cut(place, Openable.LongestPlace), attribute: true)).Append('"');
                if (!string.IsNullOrEmpty(tip))
                    xml.Append(" tooltip=\"").Append(XmlOut.Escape(tip.Length > 255 ? tip[..255] : tip, attribute: true)).Append('"');
                xml.Append("/>");
            }
            xml.Append("</hyperlinks>");
        }
        PageMargins(xml, sheet);
        if (notes.Count > 0)
        {
            var (_, drawingId) = Notes(sheet, notes, relationships);
            xml.Append("<legacyDrawing r:id=\"").Append(drawingId).Append("\"/>");
        }
        xml.Append("</worksheet>");
        if (relationships.Count > 0)
        {
            var rels = new StringBuilder(XmlOut.Declaration).Append($"<Relationships xmlns=\"{PackageRelationships}\">");
            foreach (var (id, type, target, external) in relationships)
            {
                rels.Append("<Relationship Id=\"").Append(id).Append("\" Type=\"").Append(type).Append("\" Target=\"").Append(XmlOut.Escape(target, attribute: true)).Append('"');
                if (external)
                    rels.Append(" TargetMode=\"External\"");
                rels.Append("/>");
            }
            rels.Append("</Relationships>");
            parts.Add(($"xl/worksheets/_rels/sheet{index + 1}.xml.rels", Encoding.UTF8.GetBytes(rels.ToString())));
        }
        return Encoding.UTF8.GetBytes(xml.ToString());
    }

    static string Number(double value) => value.ToString("R", CultureInfo.InvariantCulture);

    /// <summary>A column width as a workbook writes it: the pixels in widths of the widest digit, in 256ths.</summary>
    static double Width(int pixels, int digit) => Math.Truncate((double)pixels / digit * 256) / 256;

    /// <summary>
    /// A table's columns: their widths, formats, visibility and outline levels for each, and as Excel writes them. Excel
    /// writes the columns the file gives, each run of them as a col of its own width (customWidth); of a run that goes
    /// on to the grid's last column it writes the first so and the others as the default width (defaultColWidth) where
    /// they have no format of their own, else as one col without customWidth (measured with files Excel saved: B to
    /// XFD of the default style are B and the default width, S to XFD of another style S and T:XFD). Columns the file
    /// does not give are 10 characters of the default font wide (baseColWidth 10), in files of other programs as wide as
    /// LibreOffice's.
    /// </summary>
    ColumnInfo Columns(OdsSheet sheet, SheetLayout layout)
    {
        var info = new ColumnInfo();
        var usual = !ByExcel && !Ours;
        var standard = usual ? OtherStandard : (int)Math.Truncate(((256 * 10 + Math.Truncate(128.0 / layout.Digit)) / 256) * layout.Digit) + 5;
        if (usual)
        {
            info.DefaultPixels = standard;
        }
        Array.Fill(info.Pixels, standard);
        // The style a column names for its cells is that of the rows the table has. LibreOffice writes only the rows it needs.
        var rows = sheet.Rows.Count > 0 ? sheet.Rows[^1].First + sheet.Rows[^1].Count : Grid.Rows;
        info.Whole = rows >= FullHeight || sheet.Columns.Where(c => c.DefaultCellStyle != null && formats.Of(c.DefaultCellStyle) != 0).Sum(c => (long)c.Count) * rows > ManyCells;
        foreach (var column in sheet.Columns)
        {
            var style = styles.Find(column.Style, "table-column");
            var properties = style == null ? null : styles.Resolved(style, "column");
            var pixels = properties?.GetValueOrDefault("style:column-width") is { } width && OdsUnits.Points(width) is { } points
                ? (int)Math.Round(points * 96 / 72, MidpointRounding.AwayFromZero) : standard;
            if (OdsUnits.Points(properties?.GetValueOrDefault("style:column-width")) is { } wide)
            {
                wide = OdsUnits.Whole(wide);
                if (pixels != standard)
                    onPaper.Width(pixels, wide);
                sheet.Widths.Add(new(column.First, column.First + column.Count - 1, wide, 0));
            }
            var format = column.DefaultCellStyle != null ? formats.Of(column.DefaultCellStyle) : 0;
            var cellStyle = column.DefaultCellStyle;
            var hidden = column.Visibility is "collapse" or "filter";
            var level = (byte)Math.Min(column.Level, 7);
            var last = Math.Min(column.First + column.Count, Grid.Columns) - 1;
            for (var c = column.First; c <= last; c++)
            {
                info.Pixels[c] = pixels;
                info.Format[c] = format;
                info.Style[c] = cellStyle;
                info.Hidden[c] = hidden;
                info.Level[c] = level;
            }
            if (column.First > last)
                continue;
            var own = info.Whole ? format : 0;
            var shape = Shape(pixels, own, hidden, level, custom: true, layout);
            if (last == Grid.Columns - 1 && last > column.First)
            {
                Add(column.First, column.First, shape);
                if (own != 0 || hidden || level > 0)
                    Add(column.First + 1, last, Shape(pixels, own, hidden, level, custom: false, layout));
                else
                    info.DefaultPixels = pixels == standard && !usual ? 0 : pixels;
            }
            else
                Add(column.First, last, shape);
        }
        for (var c = 0; c < Grid.Columns; c++)
        {
            if (info.Runs.Count > 0 && info.Runs[^1].Format == info.Format[c])
                info.Runs[^1] = (info.Runs[^1].First, c, info.Format[c]);
            else
                info.Runs.Add((c, c, info.Format[c]));
        }
        return info;

        void Add(int first, int last, string shape)
        {
            var written = info.Written;
            if (written.Count > 0 && written[^1].Last == first - 1 && written[^1].Shape == shape)
                written[^1] = (written[^1].First, last, shape);
            else
                written.Add((first, last, shape));
        }
    }

    /// <summary>The pixels of LibreOffice's columns of 64 points.</summary>
    const int OtherStandard = 85;

    /// <summary>A col's attributes after min and max: width, format, hidden, customWidth, outline level.</summary>
    static string Shape(int pixels, int format, bool hidden, byte level, bool custom, SheetLayout layout)
    {
        var shape = new StringBuilder(" width=\"").Append(Number(Width(pixels, layout.Digit))).Append('"');
        if (format != 0)
            shape.Append(" style=\"").Append(format.ToString(CultureInfo.InvariantCulture)).Append('"');
        if (hidden)
            shape.Append(" hidden=\"1\"");
        if (custom)
            shape.Append(" customWidth=\"1\"");
        if (level > 0)
            shape.Append(" outlineLevel=\"").Append(level.ToString(CultureInfo.InvariantCulture)).Append('"');
        return shape.ToString();
    }

    /// <summary>The columns Excel writes, neighbours alike in one col.</summary>
    static void Cols(StringBuilder xml, ColumnInfo columns)
    {
        var runs = columns.Written;
        if (runs.Count == 0)
            return;
        xml.Append("<cols>");
        foreach (var (first, last, shape) in runs)
            xml.Append("<col min=\"").Append((first + 1).ToString(CultureInfo.InvariantCulture)).Append("\" max=\"").Append((last + 1).ToString(CultureInfo.InvariantCulture)).Append('"').Append(shape).Append("/>");
        xml.Append("</cols>");
    }

    /// <summary>What the file says of widths and heights, of which the workbook keeps whole pixels and quarters of them.</summary>
    readonly Printing.SaidSizes onPaper = new();

    /// <summary>Whether a row is said to have no height at all.</summary>
    bool Flat(OdsRow row) => styles.Find(row.Style, "table-row") is { } style
        && OdsUnits.Points(styles.Resolved(style, "row").GetValueOrDefault("style:row-height")) is >= 0 and < 0.01;

    /// <summary>The height a row is said to have, in points, and whether it follows what the row holds; without one it is what the default font needs.</summary>
    (double Points, bool Follows) HeightOf(OdsRow row, double usual)
    {
        if (styles.Find(row.Style, "table-row") is not { } style)
            return (usual, true);
        var properties = styles.Resolved(style, "row");
        if (OdsUnits.Points(properties.GetValueOrDefault("style:row-height")) is not { } points)
            return (usual, true);
        var kept = Ours ? Math.Min(points, 409.6) : Kept(points);
        onPaper.Height(kept, OdsUnits.Whole(points));
        return (kept, properties.GetValueOrDefault("style:use-optimal-row-height") == "true");
    }

    /// <summary>
    /// How many of a sheet's columns count for what its rows need that follow what they hold: up to the last one that any row
    /// names, but for empty cells alike up to the sheet's end (measured with LibreOffice 26.8).
    /// </summary>
    static int Counted(OdsSheet sheet)
    {
        const string Usual = "Default";
        // Beyond the columns the file gives the last of them goes on.
        var columns = sheet.Columns.ConvertAll(c => (c.First, Look: c.DefaultCellStyle ?? Usual));
        var counted = 1;
        foreach (var row in sheet.Rows)
        {
            if (row.Cells.Count == 0)
                continue;
            var end = Math.Min(row.Cells[^1].First + row.Cells[^1].Count, Grid.Columns);
            string? look = null;
            for (var i = row.Cells.Count - 1; end == Grid.Columns || look != null; i--)
            {
                if (i < 0 || row.Cells[i] is not { HasContent: false, Covered: false } cell)
                    break;
                var from = end;
                if ((cell.Style ?? row.DefaultCellStyle) is { } own)
                    from = (look ??= own) == own ? cell.First : end;
                else
                {
                    for (var k = columns.Count - 1; k >= 0 && from > cell.First && (columns[k].First >= from || (look ??= columns[k].Look) == columns[k].Look); k--)
                        from = Math.Min(from, Math.Max(columns[k].First, cell.First));
                    if (columns.Count == 0)
                        from = (look ??= Usual) == Usual ? cell.First : end;
                }
                end = from;
                if (from > cell.First)
                    break;
            }
            counted = Math.Max(counted, end);
        }
        return counted;
    }

    /// <summary>
    /// The heights the file says of the rows that follow what they hold nevertheless, or of the others: each run it says once, and those as high together, of
    /// the ones that follow only behind the first rows.
    /// </summary>
    List<Printing.SaidRun> Heights(OdsSheet sheet, bool follow)
    {
        var runs = new List<Printing.SaidRun>();
        foreach (var row in sheet.Rows)
        {
            if (styles.Find(row.Style, "table-row") is not { } style || styles.Resolved(style, "row") is not { } properties
                || properties.GetValueOrDefault("style:use-optimal-row-height") == "true" != follow || OdsUnits.Points(properties.GetValueOrDefault("style:row-height")) is not { } said)
                continue;
            var (points, last) = (OdsUnits.Whole(said), row.First + row.Count - 1);
            if (runs.Count > 0 && runs[^1] is var before && before.Last == row.First - 1 && before.Points == points && (!follow || row.First > Printing.SheetPrint.FoundAnew))
                runs[^1] = before with { Last = last };
            else
                runs.Add(new(row.First, last, points, row.Cells.Count > 0 ? row.Cells[^1].First + row.Cells[^1].Count : 0));
        }
        return runs;
    }

    /// <summary>
    /// A height as Excel keeps it: the nearest of the quarters of a pixel, each up to the next twentieth of a point, the
    /// higher one of two as near (measured: 12.1 points become 12.2, 20 become 20.1, 25 become 24.95, 42.49 become 42.4).
    /// </summary>
    static double Kept(double points)
    {
        var twentieths = Math.Round(points * 20, 6);
        var quarters = Math.Floor(twentieths / 3.75);
        var (under, over) = (Math.Ceiling(quarters * 3.75), Math.Ceiling((quarters + 1) * 3.75));
        return Math.Min((over - twentieths <= twentieths - under ? over : under) / 20, 409.6);
    }

    /// <summary>
    /// The height a sheet's rows have by default, and whether these follow what they hold: that of the longest stretch of
    /// rows that say the same, the first of two as long; the rows beyond those the file gives are a stretch as well, as
    /// high as the default font needs (measured).
    /// </summary>
    (double Points, bool Follows) UsualHeight(OdsSheet sheet, double usual)
    {
        var (best, most, now, count) = ((usual, true), 0, (usual, true), 0);
        void Next((double, bool) height, int rows)
        {
            count = height == now ? count + rows : rows;
            now = height;
            if (count > most)
                (best, most) = (now, count);
        }
        foreach (var row in sheet.Rows)
            Next(HeightOf(row, usual), row.Count);
        Next((usual, true), Grid.Rows - (sheet.Rows.Count > 0 ? sheet.Rows[^1].First + sheet.Rows[^1].Count : 0));
        // Without any height the rows are hidden: how high they were the file does not say.
        return best.Item1 > 0 ? best : (usual, true);
    }

    /// <summary>Whether a formula is a lookup and nothing else.</summary>
    static bool Looks(string formula) => formula.EndsWith(')')
        && (formula.StartsWith("VLOOKUP(", StringComparison.Ordinal) || formula.StartsWith("HLOOKUP(", StringComparison.Ordinal) || formula.StartsWith("LOOKUP(", StringComparison.Ordinal));

    /// <summary>
    /// The error a cell's text names: in English, in German, or by the numbers LibreOffice has for what Excel has no
    /// error of its own for (Err:502, "invalid argument"); any other is #VALUE!.
    /// </summary>
    static string Error(string text)
    {
        if (CellErrors.TryParse(text, out var error))
            return error.Text();
        foreach (var known in (ReadOnlySpan<CellError>)[CellError.Null, CellError.Value, CellError.Reference, CellError.Name, CellError.Number, CellError.NotAvailable])
            if (Culture.DeDE.ErrorText(known).Equals(text, StringComparison.OrdinalIgnoreCase))
                return known.Text();
        return (text.LastIndexOf(':') is >= 0 and var at && int.TryParse(text.AsSpan(at + 1), NumberStyles.None, CultureInfo.InvariantCulture, out var number) ? number : 0) switch
        {
            503 or 523 => "#NUM!",
            >= 508 and <= 517 or 525 => "#NAME?",
            524 => "#REF!",
            532 => "#DIV/0!",
            _ => "#VALUE!",
        };
    }

    /// <summary>
    /// A cell's value and formula as the markup after its reference ('&gt;&lt;v&gt;1&lt;/v&gt;&lt;/c&gt;'); null for a
    /// cell without either. The value is the one office:value-type says (of calcext:value-type only that it is an error,
    /// which LibreOffice calls an empty text otherwise), none for a formula without one; every formula is marked to be calculated (ca), as Excel marks the formulas it reads
    /// from these files. Until it calculates Excel itself holds 0 for a formula that refers to a sheet by name or to a
    /// named expression and an empty text for one without a value; here the file's values stand.
    /// </summary>
    string? Content(OdsCell cell, int row, int column, string? styleName)
    {
        string? Labelled(string label)
        {
            if (labelled.Count == 0 || labelled[^1] != (reading!, row, column))
                labelled.Add((reading!, row, column));
            return labels.Find(label, reading!, row, column, renamed);
        }
        string? formula = null;
        var array = "";
        if (cell.Formula is { } written)
        {
            formula = OdsFormulas.Read(written, renamed, written.Contains('\'') ? Labelled : null, FileOf);
            // An error typed into a cell is written as the formula of it, its type beside it (see the writer). Excel writes both
            // without that and reads both as formulas.
            if (cell is { ValueType: "error", ExtType: "error", Matrix: false } && formula is ['#', ..] && CellErrors.TryParse(formula, out _))
                formula = null;
            if (formula != null && cell.Matrix && column == cell.First)
            {
                var right = Math.Min(column + cell.MatrixColumns, Grid.Columns) - 1;
                var bottom = Math.Min(row + cell.MatrixRows, Grid.Rows) - 1;
                array = " t=\"array\" ref=\"" + CellRef.ColumnName(column) + (row + 1).ToString(CultureInfo.InvariantCulture) + ":"
                        + CellRef.ColumnName(right) + (bottom + 1).ToString(CultureInfo.InvariantCulture) + "\"";
                if ((bottom > row || right > column) && matrices.Count < MaxMerges)
                    matrices.Add((row, column, bottom, right));
            }
        }
        // A text in a range an array formula fills is one of its results, not one of the workbook's own.
        var result = formula != null;
        if (!result && matrices.Count > 0)
        {
            matrices.RemoveAll(m => m.Bottom < row);
            result = matrices.Exists(m => row >= m.Top && column >= m.Left && column <= m.Right);
        }
        var type = cell.ExtType == "error" ? "error" : cell.ValueType;
        string? kind = null;
        string? value = null;
        if (type == "error")
        {
            kind = "e";
            value = Error((cell.StringValue is { Length: > 0 } said ? said : Text(cell) ?? "").Trim());
        }
        else
        {
            switch (type)
            {
                case "float" or "percentage" or "currency":
                    if (double.TryParse(cell.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number))
                    {
                        value = Number(number);
                        // An empty cell that an array holds shows nothing, nor does one a lookup finds; any other formula gives 0 of it (measured with LibreOffice 26.8).
                        if (number == 0 && Text(cell) == "" && (formula == null ? result : cell.Matrix || Looks(formula)) && reading!.Nothing.Count < MaxMerges)
                            reading.Nothing.Add((row, column));
                    }
                    break;
                case "date":
                    if (cell.DateValue != null && Serial(cell.DateValue) is { } serial)
                        value = Number(serial);
                    break;
                case "time":
                    if (cell.TimeValue != null && Duration(cell.TimeValue) is { } days)
                        value = Number(days);
                    break;
                case "boolean":
                    kind = "b";
                    value = cell.BooleanValue == "true" || double.TryParse(cell.BooleanValue ?? cell.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var flag) && flag != 0 ? "1" : "0";
                    break;
                case "string":
                    {
                        // The text office:string-value gives before that of the paragraphs (measured: string-value "-" over a paragraph of dashes).
                        var text = cell.StringValue ?? Text(cell);
                        // A text of nothing is no value (measured: an empty paragraph is an empty cell), but that of a formula.
                        if (string.IsNullOrEmpty(text) && formula == null)
                            break;
                        text ??= "";
                        if (text.Length > MaxText)
                            text = text[..MaxText];
                        if (result)
                        {
                            kind = "str";
                            value = XlsxStrings.Escape(text);
                        }
                        else
                        {
                            kind = "s";
                            value = (Rich(cell, text, styleName) is { } runs ? strings.Rich(runs) : strings.Plain(text)).ToString(CultureInfo.InvariantCulture);
                        }
                        break;
                    }
                case null:
                    if (formula == null && Text(cell) is { Length: > 0 } plain)
                    {
                        kind = "s";
                        plain = plain.Length > MaxText ? plain[..MaxText] : plain;
                        value = (Rich(cell, plain, styleName) is { } runs ? strings.Rich(runs) : strings.Plain(plain)).ToString(CultureInfo.InvariantCulture);
                    }
                    else if (formula != null && !ByExcel && !Ours && Text(cell) == "")
                    {
                        // Older programs say nothing of a result that is a text of nothing, but have its empty paragraph; a formula that was never calculated has none.
                        (kind, value) = ("str", "");
                    }
                    break;
            }
        }
        if (formula == null && value == null)
            return null;
        valueless |= value == null;
        if (formula != null)
        {
            counted++;
            zeros += kind == null && value == "0" ? 1 : 0;
        }
        var markup = new StringBuilder();
        if (kind != null)
            markup.Append(" t=\"").Append(kind).Append('"');
        markup.Append('>');
        if (formula != null)
            markup.Append("<f").Append(array).Append(" ca=\"1\">").Append(XmlOut.Escape(formula, attribute: false)).Append("</f>");
        if (value is { Length: 0 })
            markup.Append("<v/>");
        else if (value != null && kind == "str" && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[^1])))
            markup.Append("<v xml:space=\"preserve\">").Append(value).Append("</v>");
        else if (value != null)
            markup.Append("<v>").Append(value).Append("</v>");
        markup.Append("</c>");
        return markup.ToString();
    }

    /// <summary>The table whose cells are being written.</summary>
    OdsSheet? reading;

    /// <summary>The cells whose formulas name others by labels, or by what stands for none.</summary>
    readonly List<(OdsSheet Sheet, int Row, int Column)> labelled = [];

    /// <summary>The ranges the array formulas read so far on a sheet fill.</summary>
    readonly List<(int Top, int Left, int Bottom, int Right)> matrices = [];

    /// <summary>The fonts of runs within cells, by the cells' style and the runs' own.</summary>
    readonly Dictionary<(string?, string?), string> runFonts = [];

    /// <summary>
    /// The runs of a cell's text whose letters look otherwise than the cell's, each with its whole font as Excel writes
    /// them; null for a text of one look, and one the file gives another value for.
    /// </summary>
    string? Rich(OdsCell cell, string text, string? styleName)
    {
        if (cell.Paragraphs is not { Count: > 0 } paragraphs || !paragraphs.Exists(p => p.Runs.Exists(r => r.Style != null)) || Text(cell) != text)
            return null;
        string Look(string? span)
        {
            if (runFonts.TryGetValue((styleName, span), out var font))
                return font;
            var letters = new Dictionary<string, string>(styles.Resolved(styles.Find(styleName, "table-cell") ?? formats.DefaultStyle, "text"), StringComparer.Ordinal);
            var linked = span is [OdsText.Link, ..];
            var said = styles.Said(styles.Find(linked ? span![1..] : span, "text"), "text");
            OdsStyles.Lay(letters, said);
            // Links are dark blue in LibreOffice's cells, whatever the cell says, but where a span about them has a color, be it the automatic one (measured).
            if (linked && !said.ContainsKey("fo:color") && said.GetValueOrDefault("style:use-window-font-color") != "true")
            {
                letters.Remove("style:use-window-font-color");
                letters["fo:color"] = "#000080";
            }
            return runFonts[(styleName, span)] = formats.Font(letters).Replace("font>", "rPr>", StringComparison.Ordinal).Replace("<name ", "<rFont ", StringComparison.Ordinal);
        }
        var own = Look(null);
        var runs = new List<(string Font, StringBuilder Text)>();
        foreach (var (paragraph, line) in paragraphs.Select((p, i) => (p, i)))
        {
            foreach (var (part, span) in line == 0 ? paragraph.Runs : [("\n", null), .. paragraph.Runs])
            {
                // A line break has the look of what stands before it.
                var font = part == "\n" && span == null && runs.Count > 0 ? runs[^1].Font : Look(span);
                if (runs.Count == 0 || runs[^1].Font != font)
                    runs.Add((font, new StringBuilder()));
                runs[^1].Text.Append(part);
            }
        }
        // Of LibreOffice's texts also one with a style of its own that says what the cell says: its row is as high as such a text needs.
        if (runs.TrueForAll(r => r.Font == own) && (ByExcel || Ours || !paragraphs.Exists(p => p.Runs.Exists(r => r.Style != null && (r.Style is [OdsText.Link, ..] || styles.Said(styles.Find(r.Style, "text"), "text").Any())))))
            return null;
        return string.Concat(runs.Select(r => "<r>" + r.Font + XlsxStrings.Text(r.Text.ToString()) + "</r>"));
    }

    /// <summary>A cell's text: its paragraphs, one line each.</summary>
    internal static string? Text(OdsCell cell) =>
        cell.Paragraphs is { Count: > 0 } paragraphs ? string.Join("\n", paragraphs.Select(p => p.Text)) : null;

    /// <summary>The sheet's window: selected where it is in front, the grid, the zoom, the panes frozen, the cell the cursor is in.</summary>
    void View(StringBuilder xml, OdsSheet sheet, bool active, OdsSettings settings)
    {
        xml.Append("<sheetViews><sheetView");
        if (active)
            xml.Append(" tabSelected=\"1\"");
        if (settings.Flag(sheet.Source, "ShowGrid") == false)
            xml.Append(" showGridLines=\"0\"");
        if (!ByExcel && settings.Flag(sheet.Source, "ShowZeroValues") == false)
            xml.Append(" showZeros=\"0\"");
        if (sheet.RightToLeft)
            xml.Append(" rightToLeft=\"1\"");
        if (settings.Integer(sheet.Source, "ZoomValue") is { } zoom && zoom != 100 && zoom is >= 10 and <= 400)
            xml.Append(" zoomScale=\"").Append(zoom.ToString(CultureInfo.InvariantCulture)).Append("\" zoomScaleNormal=\"").Append(zoom.ToString(CultureInfo.InvariantCulture)).Append('"');
        xml.Append(" workbookViewId=\"0\"");
        var frozenColumns = settings.Integer(sheet.Source, "HorizontalSplitMode") == 2 ? settings.Integer(sheet.Source, "HorizontalSplitPosition") ?? 0 : 0;
        var frozenRows = settings.Integer(sheet.Source, "VerticalSplitMode") == 2 ? settings.Integer(sheet.Source, "VerticalSplitPosition") ?? 0 : 0;
        frozenColumns = Math.Clamp(frozenColumns, 0, Grid.Columns - 1);
        frozenRows = Math.Clamp(frozenRows, 0, Grid.Rows - 1);
        var cursorColumn = Math.Clamp(settings.Integer(sheet.Source, "CursorPositionX") ?? 0, 0, Grid.Columns - 1);
        var cursorRow = Math.Clamp(settings.Integer(sheet.Source, "CursorPositionY") ?? 0, 0, Grid.Rows - 1);
        var cursor = CellRef.ColumnName(cursorColumn) + (cursorRow + 1).ToString(CultureInfo.InvariantCulture);
        if (frozenColumns == 0 && frozenRows == 0)
        {
            if (cursor == "A1")
                xml.Append("/>");
            else
                xml.Append("><selection activeCell=\"").Append(cursor).Append("\" sqref=\"").Append(cursor).Append("\"/></sheetView>");
            xml.Append("</sheetViews>");
            return;
        }
        var topLeft = CellRef.ColumnName(frozenColumns) + (frozenRows + 1).ToString(CultureInfo.InvariantCulture);
        var pane = frozenColumns > 0 && frozenRows > 0 ? "bottomRight" : frozenRows > 0 ? "bottomLeft" : "topRight";
        xml.Append("><pane");
        if (frozenColumns > 0)
            xml.Append(" xSplit=\"").Append(frozenColumns.ToString(CultureInfo.InvariantCulture)).Append('"');
        if (frozenRows > 0)
            xml.Append(" ySplit=\"").Append(frozenRows.ToString(CultureInfo.InvariantCulture)).Append('"');
        xml.Append(" topLeftCell=\"").Append(topLeft).Append("\" activePane=\"").Append(pane).Append("\" state=\"frozen\"/>");
        xml.Append("<selection pane=\"").Append(pane).Append("\" activeCell=\"").Append(cursor).Append("\" sqref=\"").Append(cursor).Append("\"/>");
        xml.Append("</sheetView></sheetViews>");
    }

    /// <summary>What a layout says of the margin at one of its sides, or of that at all of them.</summary>
    static string? Side(System.Xml.Linq.XElement? element, string name) =>
        (string?)element?.Attribute(OdsNs.XFo + name) ?? (name.StartsWith("margin-", StringComparison.Ordinal) ? (string?)element?.Attribute(OdsNs.XFo + "margin") : null);

    /// <summary>The margins of the page the table is printed on: those of its master page's layout, the header's and footer's height added to the top and bottom.</summary>
    void PageMargins(StringBuilder xml, OdsSheet sheet)
    {
        var tableStyle = styles.Find(sheet.StyleName, "table");
        var master = tableStyle?.MasterPage ?? "Default";
        double left = 0.7875, right = 0.7875, top = 1.05277777777778, bottom = 1.05277777777778, header = 0.7875, footer = 0.7875;
        if (styles.MasterPages.TryGetValue(master, out var page) && (string?)page.Attribute(OdsNs.XStyle + "page-layout-name") is { } layoutName
            && styles.PageLayouts.TryGetValue(layoutName, out var layout))
        {
            var properties = layout.Element(OdsNs.XStyle + "page-layout-properties");
            double Inches(System.Xml.Linq.XElement? element, string name, double fallback) =>
                OdsUnits.Points(Side(element, name)) is { } points ? points / 72 : fallback;
            left = Inches(properties, "margin-left", left);
            right = Inches(properties, "margin-right", right);
            header = Inches(properties, "margin-top", header);
            footer = Inches(properties, "margin-bottom", footer);
            var headerHeight = Inches(layout.Element(OdsNs.XStyle + "header-style")?.Element(OdsNs.XStyle + "header-footer-properties"), "min-height", 0);
            var footerHeight = Inches(layout.Element(OdsNs.XStyle + "footer-style")?.Element(OdsNs.XStyle + "header-footer-properties"), "min-height", 0);
            top = header + headerHeight;
            bottom = footer + footerHeight;
            // Our writer leaves out an empty header without room and says where it would stand.
            double Own(string name, double fallback) => OdsUnits.Points((string?)properties?.Attribute(Docx.Wml.Own + name)) is { } points ? points / 72 : fallback;
            (header, footer) = (Own("header", header), Own("footer", footer));
        }
        xml.Append("<pageMargins left=\"").Append(Number(left)).Append("\" right=\"").Append(Number(right)).Append("\" top=\"").Append(Number(top))
            .Append("\" bottom=\"").Append(Number(bottom)).Append("\" header=\"").Append(Number(header)).Append("\" footer=\"").Append(Number(footer)).Append("\"/>");
    }
}
