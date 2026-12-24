using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Breaks the texts in the first column of a range anew, so that each row holds as much as fits over the range's columns (Excel's Fill, Justify). All of it was asked of Excel
/// (tests/corpus/xlsx/questions/vba/vbacommands/03-justify): what is broken is each run of rows with texts, blank rows between them stay; a line is measured in the font of the cell it comes
/// into; lines end at blanks alone, a word that is too long stays whole.
/// </summary>
static class Justifier
{
    /// <returns>The lines from the range's first row on, null for a row that stays blank.</returns>
    /// <exception cref="InvalidOperationException">A cell of the first column holds something else than a text.</exception>
    public static List<string?> Lines(Worksheet sheet, RangeRef range)
    {
        var all = 0;
        for (var c = range.Column; c <= range.LastColumn; c++)
            all += sheet.ColumnPixels(c);
        var (rows, open) = (new List<string?>(), new List<string>());
        var last = Math.Min(range.LastRow, sheet.Cells.RowCount - 1);
        for (var r = range.Row; r <= last; r++)
        {
            if (sheet.Cells.TryGet(r, range.Column, out var cell) && (cell.Formula != null || cell.Kind is not (ValueKind.Empty or ValueKind.Text)))
                throw new InvalidOperationException("Only cells with texts can be justified, no numbers and no formulas.");
            if (sheet[r, range.Column].Text is { Length: > 0 } text)
                open.Add(text);
            else
            {
                Close();
                rows.Add(null);
            }
        }
        Close();
        while (rows.Count > 0 && rows[^1] == null)
            rows.RemoveAt(rows.Count - 1);
        return rows;

        void Close()
        {
            if (open.Count == 0)
                return;
            // Blanks before a text go, those behind it where another one follows (measured).
            var text = string.Join(' ', open.Select((t, i) => i < open.Count - 1 ? t.Trim(' ') : t.TrimStart(' '))).TrimStart(' ');
            open.Clear();
            var start = 0;
            while (start < text.Length)
            {
                var widths = Font(sheet, range.Row + rows.Count, range.Column);
                // Free stays the room before a text in a cell, a quarter of the font's widest digit rounded up, and the pixel of the grid line (measured with fonts of 8 to 24 points).
                var room = all - (widths.DigitWidth + 3) / 4 - 1;
                var (end, at, width) = (-1, start, 0);
                while (true)
                {
                    var next = at < text.Length ? text.IndexOf(' ', at) : -1;
                    var stop = next < 0 ? text.Length : next;
                    width += widths.Width(text.AsSpan(at, stop - at));
                    if (end >= 0 && width > room)
                        break;
                    end = stop;
                    if (next < 0)
                        break;
                    width += widths.Width(' ');
                    at = next + 1;
                }
                rows.Add(text[start..end]);
                start = end + 1;
            }
        }
    }

    /// <summary>The widths of the font of a cell, of its first letters where it has several.</summary>
    static FontWidths Font(Worksheet sheet, int row, int column)
    {
        var book = sheet.Workbook;
        var font = book.Styles.CellFormat(sheet.FormatIndex(row, column)).Font;
        if (sheet.RichText(row, column) is { } rich && rich.Runs(font, book.Styles.DefaultFont) is { Count: > 0 } runs)
            font = runs[0].Font;
        return book.TextMeasurer.Shown(font.Name, font.Size, font.Bold, font.Italic, 100, font.Family);
    }
}
