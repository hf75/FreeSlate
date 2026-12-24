using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>
    /// Breaks the texts in the first column of a range anew so that each row holds as many words as fit over the range's columns (Fill, Justify): texts in rows that follow each other are one, blank
    /// rows between them stay. Only the values change, no formats.
    /// </summary>
    /// <param name="below">Whether the text may go on below the range where that has too few rows, over what stands there; Excel asks for that.</param>
    /// <returns>False where the text needs more rows than the range has and may not go on: nothing is changed then.</returns>
    /// <exception cref="InvalidOperationException">The first column holds a number or a formula, a merged cell is in the way, or a cell is locked.</exception>
    public bool Justify(RangeRef range, bool below = false)
    {
        Checked(range);
        Load();
        var lines = Justifier.Lines(this, range);
        if (lines.Count > range.Rows && !below)
            return false;
        var last = Math.Max(range.Row + lines.Count - 1, Math.Min(range.LastRow, UsedRange?.LastRow ?? 0));
        if (last >= Grid.Rows)
            throw new InvalidOperationException("The text would go beyond the last row.");
        if (lines.Count == 0 || last < range.Row)
            return true;
        var area = new RangeRef(range.Row, range.Column, last, range.Column);
        RangeEditor.Locked(this, area);
        RangeEditor.Refuse(this, area, merges: true, contents: true);
        for (var r = area.Row; r <= area.LastRow; r++)
        {
            var line = r - area.Row < lines.Count ? lines[r - area.Row] : null;
            if (line == (this[r, area.Column].Text is { Length: > 0 } had ? had : null) && RichText(r, area.Column) == null)
                continue;
            SetValue(r, area.Column, line ?? CellValue.Empty);
        }
        return true;
    }

    /// <summary>Breaks the texts in the first column of a range anew ("A1:C20").</summary>
    public bool Justify(string range, bool below = false) => Justify(RangeRef.Parse(range), below);
}
