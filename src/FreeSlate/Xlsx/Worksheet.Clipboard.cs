using System.Net;
using System.Text;
using FreeSlate.Rendering;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Rich;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

// Cells for and from other programs, in the forms a clipboard carries: text with tabs between the cells, a table in HTML.
// Within workbooks CopyCells and MoveCells take everything along.
public sealed partial class Worksheet
{
    const long MostPictures = 16 << 20;

    /// <summary>
    /// The cells of a range as text for other programs: what each shows, tabs between the cells and a line break after
    /// each row; a text that holds one of these stands between quotation marks. A picture in a cell is its alternative text
    /// and a check box TRUE or FALSE, as Excel saves them in files of text. Rows a filter hides are left out.
    /// </summary>
    public string CopyText(RangeRef range)
    {
        range = Used(range);
        var text = new StringBuilder();
        foreach (var row in Copied(range))
        {
            for (var column = range.Column; column <= range.LastColumn; column++)
            {
                if (column > range.Column)
                    text.Append('\t');
                var shown = ShowsNoText(row, column) ? Called(row, column) : Text(row, column, 100);
                if (shown.AsSpan().IndexOfAny('\t', '\n', '\r') >= 0)
                    text.Append('"').Append(shown.Replace("\"", "\"\"", StringComparison.Ordinal)).Append('"');
                else
                    text.Append(shown);
            }
            text.Append("\r\n");
        }
        return text.ToString();
    }

    /// <inheritdoc cref="CopyText(RangeRef)"/>
    public string CopyText(string range) => CopyText(RangeRef.Parse(range));

    /// <summary>
    /// The cells of a range as a table in HTML with the look they show (<see cref="DisplayFormat(int, int)"/>): fonts,
    /// colors, fills, lines, alignment, merged cells, links, pictures in cells. Rows a filter hides and hidden columns are left out.
    /// </summary>
    public string CopyHtml(RangeRef range)
    {
        range = Used(range);
        var rows = Copied(range).ToList();
        var columns = Enumerable.Range(range.Column, range.LastColumn - range.Column + 1).Where(c => !IsColumnHidden(c)).ToList();
        var links = Hyperlinks;
        var sent = 0L;
        var html = new StringBuilder("<table style=\"border-collapse:collapse\">\n<colgroup>");
        foreach (var column in columns)
            html.Append($"<col style=\"width:{ColumnPixels(column)}px\">");
        html.Append("</colgroup>\n");
        foreach (var row in rows)
        {
            html.Append($"<tr style=\"height:{Units.Css(RowHeight(row))}pt\">");
            foreach (var column in columns)
            {
                var merged = MergedRange(row, column);
                if (merged is { } whole && (whole.Row != row && rows.Contains(whole.Row) || whole.Column != column && columns.Contains(whole.Column)))
                    continue;
                var spans = merged is { } spanned
                    ? Span("rowspan", rows.Count(r => r >= spanned.Row && r <= spanned.LastRow)) + Span("colspan", columns.Count(c => c >= spanned.Column && c <= spanned.LastColumn)) : "";
                // Excel writes the logical value of a check box and the picture of a cell (measured with a range published as HTML).
                var text = ShowsNoText(row, column) ? Called(row, column) : Text(row, column, 100);
                var shown = this[row, column].Rich?.Picture is { } picture && Image(picture, row, column) is { } drawn ? drawn : RichText(row, column) is { } rich && rich.Text == text && TextRuns(row, column) is { Count: > 0 } runs
                    ? string.Concat(runs.Select((run, i) => i == 0 ? Encoded(run.Text) : $"<span style=\"{WebUtility.HtmlEncode(Look(run.Font))}\">{Encoded(run.Text)}</span>"))
                    : Encoded(text);
                if (links.FirstOrDefault(l => l.Range.Contains(row, column)) is { Address: { Length: > 0 } address })
                    shown = $"<a href=\"{WebUtility.HtmlEncode(address)}\">{shown}</a>";
                html.Append($"<td{spans} style=\"{WebUtility.HtmlEncode(Look(row, column))}\">{shown}</td>");
            }
            html.Append("</tr>\n");
        }
        return html.Append("</table>\n").ToString();

        // As large as the cell lets it be; pictures beyond 16 MB together are given as their alternative texts.
        string? Image(CellPicture picture, int row, int column)
        {
            if (picture.Shown is not { } own || Pictures.Get(own.Source) is not { } file || (sent += file.Bytes.Length) > MostPictures)
                return null;
            var scale = Math.Min(ColumnPixels(column) / own.Width, RowHeight(row) * 96 / 72 / own.Height);
            return $"<img src=\"{Pictures.DataUri(own.Source)}\" alt=\"{WebUtility.HtmlEncode(picture.Description)}\" width=\"{Math.Max(1, (int)(own.Width * scale))}\" height=\"{Math.Max(1, (int)(own.Height * scale))}\">";
        }

        static string Span(string name, int count) => count > 1 ? $" {name}=\"{count}\"" : "";

        static string Encoded(string text) =>
            WebUtility.HtmlEncode(text).Replace("\r\n", "\n", StringComparison.Ordinal).Replace("\n", "<br>", StringComparison.Ordinal);
    }

    /// <inheritdoc cref="CopyHtml(RangeRef)"/>
    public string CopyHtml(string range) => CopyHtml(RangeRef.Parse(range));

    /// <summary>
    /// Enters text from another program from a cell on: each line a row, tabs between its cells, what stands between
    /// quotation marks one cell whatever it holds. Each text is taken as if typed (<see cref="Enter(int, int, string)"/>).
    /// </summary>
    /// <returns>The cells that were given something.</returns>
    /// <exception cref="InvalidOperationException">A cell is locked, or the text reaches beyond the grid.</exception>
    public RangeRef PasteText(CellRef cell, string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        Check(cell.Row, cell.Column);
        var lines = Lines(text);
        var last = new CellRef(cell.Row + lines.Count - 1, cell.Column + lines.Max(l => l.Count) - 1);
        if (last.Row >= Grid.Rows || last.Column >= Grid.Columns)
            throw new InvalidOperationException("The text reaches beyond the end of the sheet.");
        for (var r = 0; r < lines.Count; r++)
        {
            for (var c = 0; c < lines[r].Count; c++)
            {
                if (!CanEdit(cell.Row + r, cell.Column + c))
                    throw new InvalidOperationException(Editing.Refusals.Protected);
            }
        }
        for (var r = 0; r < lines.Count; r++)
        {
            for (var c = 0; c < lines[r].Count; c++)
                EnterOnly(cell.Row + r, cell.Column + c, lines[r][c]);
        }
        return new RangeRef(cell, last);
    }

    /// <inheritdoc cref="PasteText(CellRef, string)"/>
    public RangeRef PasteText(string cell, string text) => PasteText(CellRef.Parse(cell), text);

    static List<List<string>> Lines(string text)
    {
        var lines = new List<List<string>> { new() };
        for (var i = 0; ; i++)
        {
            var field = new StringBuilder();
            if (i < text.Length && text[i] == '"')
            {
                for (i++; i < text.Length; i++)
                {
                    if (text[i] != '"')
                        field.Append(text[i]);
                    else if (i + 1 < text.Length && text[i + 1] == '"')
                        field.Append(text[i++]);
                    else
                    {
                        i++;
                        break;
                    }
                }
            }
            for (; i < text.Length && text[i] is not ('\t' or '\r' or '\n'); i++)
                field.Append(text[i]);
            lines[^1].Add(field.ToString());
            if (i >= text.Length)
                break;
            if (text[i] == '\t')
                continue;
            if (text[i] == '\r' && i + 1 < text.Length && text[i + 1] == '\n')
                i++;
            // The line break at the end of the last line begins none.
            if (i == text.Length - 1)
                break;
            lines.Add([]);
        }
        return lines;
    }

    /// <summary>The part of a range that can hold anything: of whole rows and columns as much as the sheet uses.</summary>
    RangeRef Used(RangeRef range)
    {
        range = Checked(range);
        Load();
        var used = UsedRange ?? new RangeRef(range.First);
        return range with
        {
            LastRow = range.LastRow == Grid.Rows - 1 ? Math.Max(range.Row, Math.Min(range.LastRow, used.LastRow)) : range.LastRow,
            LastColumn = range.LastColumn == Grid.Columns - 1 ? Math.Max(range.Column, Math.Min(range.LastColumn, used.LastColumn)) : range.LastColumn,
        };
    }

    /// <summary>The rows of a range that are copied: all but those a filter hides.</summary>
    IEnumerable<int> Copied(RangeRef range)
    {
        var filtered = new List<RangeRef>();
        Sorting.Filtering.Buttons(this, filtered);
        for (var row = range.Row; row <= range.LastRow; row++)
        {
            if (!IsRowHidden(row) || !filtered.Exists(f => row > f.Row && row <= f.LastRow))
                yield return row;
        }
    }

    /// <summary>What a font looks like, in the words of CSS.</summary>
    string Look(CellFont font)
    {
        var css = new StringBuilder(font.Italic ? "font:italic " : "font:");
        css.Append(font.Bold ? "bold " : "").Append(Units.Css(font.Size)).Append("pt '").Append(font.Name).Append('\'');
        if (font.Color is { } color && Workbook.Styles.Resolve(color) is { } ink and not 0)
            css.Append($";color:#{ink:x6}");
        var lines = (font.Underline != UnderlineStyle.None ? " underline" : "") + (font.Strike ? " line-through" : "");
        if (lines.Length > 0)
            css.Append(";text-decoration:").Append(lines.AsSpan(1));
        return css.Append(font.VerticalAlign switch { FontVerticalAlign.Superscript => ";vertical-align:super", FontVerticalAlign.Subscript => ";vertical-align:sub", _ => "" }).ToString();
    }

    /// <summary>What a cell looks like, in the words of CSS.</summary>
    string Look(int row, int column)
    {
        var (format, styles) = (DisplayFormat(row, column), Workbook.Styles);
        var css = new StringBuilder(Look(format.Font));
        if (format.Fill.Pattern != FillPattern.None && Color(format.Fill.Pattern == FillPattern.Solid ? format.Fill.Foreground : format.Fill.Background) is { } fill)
            css.Append($";background:#{fill:x6}");
        foreach (var (side, edge) in new[] { ("top", format.Border.Top), ("right", format.Border.Right), ("bottom", format.Border.Bottom), ("left", format.Border.Left) })
        {
            if (edge.Style != BorderStyle.None)
                css.Append($";border-{side}:{Line(edge.Style)} #{Color(edge.Color) ?? 0:x6}");
        }
        var alignment = format.Alignment;
        var across = alignment.Horizontal switch
        {
            HorizontalAlignment.Left or HorizontalAlignment.Fill => "left",
            HorizontalAlignment.Center or HorizontalAlignment.CenterContinuous => "center",
            HorizontalAlignment.Right => "right",
            HorizontalAlignment.Justify or HorizontalAlignment.Distributed => "justify",
            _ when this[row, column].Rich?.Picture != null => null,
            _ => RichShown.Of(this[row, column], Workbook.Culture).Kind switch { ValueKind.Number => "right", ValueKind.Logical or ValueKind.Error => "center", _ => null },
        };
        if (across != null)
            css.Append(";text-align:").Append(across);
        css.Append(alignment.Vertical switch { VerticalAlignment.Top => ";vertical-align:top", VerticalAlignment.Bottom => ";vertical-align:bottom", _ => ";vertical-align:middle" });
        css.Append(alignment.WrapText ? ";white-space:pre-wrap" : ";white-space:nowrap");
        if (alignment.Indent > 0)
            css.Append($";padding-{(alignment.Horizontal == HorizontalAlignment.Right ? "right" : "left")}:{alignment.Indent * 9}px");
        return css.ToString();

        uint? Color(StyleColor? color) => color is { } given ? styles.Resolve(given) : null;

        static string Line(BorderStyle style) => style switch
        {
            BorderStyle.Medium => "2px solid",
            BorderStyle.Thick => "3px solid",
            BorderStyle.Double => "3px double",
            BorderStyle.Hair or BorderStyle.Dotted => "1px dotted",
            BorderStyle.Dashed or BorderStyle.DashDot or BorderStyle.DashDotDot => "1px dashed",
            BorderStyle.MediumDashed or BorderStyle.MediumDashDot or BorderStyle.MediumDashDotDot or BorderStyle.SlantDashDot => "2px dashed",
            _ => "1px solid",
        };
    }
}
