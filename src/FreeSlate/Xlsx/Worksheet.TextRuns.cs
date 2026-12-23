using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Strings;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

// Texts whose pieces have fonts of their own. As Excel keeps them (measured): the cell's font is that of the text's first
// piece, a font given to the whole cell is given to every piece, and a text all of whose pieces look alike is a plain one.
public sealed partial class Worksheet
{
    /// <summary>The pieces of a cell's text in the order they stand, each in its font: one for a text in the cell's own font, none for a cell without a text.</summary>
    public IReadOnlyList<RichTextRun> TextRuns(int row, int column)
    {
        Load();
        ref readonly var cell = ref Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell) || cell.TextItem is not { } item)
            return [];
        var font = Workbook.Styles.CellFormat(cell.Style).Font;
        return item is RichText rich && rich.Runs(font, Workbook.Styles.DefaultFont) is { Count: > 0 } runs ? runs : [new RichTextRun(item.ToString()!, font)];
    }

    /// <summary>The pieces of the text of a cell by its name ("B3").</summary>
    public IReadOnlyList<RichTextRun> TextRuns(string cell) => CellRef.Parse(cell) is var at ? TextRuns(at.Row, at.Column) : [];

    /// <summary>Gives a cell a text made of pieces, each in its font. The cell's own font becomes that of the first piece, as in Excel.</summary>
    public void SetTextRuns(int row, int column, IReadOnlyList<RichTextRun> runs)
    {
        ArgumentNullException.ThrowIfNull(runs);
        var text = string.Concat(runs.Select(run => run.Text));
        if (text.Length == 0)
        {
            SetValue(row, column, default);
            return;
        }
        SetValue(row, column, text);
        var font = runs.First(run => run.Text.Length > 0).Font;
        if (Workbook.Styles.CellFormat(StyleIndex(row, column)).Font != font)
        {
            var change = new FormatChange
            {
                FontName = font.Name, FontScheme = font.Scheme, FontSize = font.Size, Bold = font.Bold, Italic = font.Italic, Strike = font.Strike,
                Underline = font.Underline, VerticalAlign = font.VerticalAlign, FontColor = font.Color ?? new StyleColor(ColorKind.Automatic, 0),
                FontOutline = font.Outline, FontShadow = font.Shadow, FontCondense = font.Condense, FontExtend = font.Extend,
            };
            Restyle(new RangeRef(row, column, row, column), index => Workbook.Styles.EnsureChanged(index, change));
        }
        PutRuns(row, column, runs);
    }

    /// <inheritdoc cref="SetTextRuns(int, int, IReadOnlyList{RichTextRun})"/>
    public void SetTextRuns(string cell, params IReadOnlyList<RichTextRun> runs)
    {
        var at = CellRef.Parse(cell);
        SetTextRuns(at.Row, at.Column, runs);
    }

    /// <summary>
    /// Changes the font of some characters of a cell's text. A number, a formula and an empty cell have one font only: the
    /// change is the whole cell's, as in Excel.
    /// </summary>
    /// <param name="start">The first of the characters, from 0.</param>
    /// <param name="length">How many they are; those beyond the text's end do not count.</param>
    /// <param name="change">What of the font changes; a change of anything else is refused (<see cref="ArgumentException"/>).</param>
    public void FormatText(int row, int column, int start, int length, FormatChange change)
    {
        ArgumentNullException.ThrowIfNull(change);
        ArgumentOutOfRangeException.ThrowIfNegative(start);
        ArgumentOutOfRangeException.ThrowIfNegative(length);
        change.Check();
        if ((change.Parts & ~FormatParts.Font) != 0)
            throw new ArgumentException("Characters of a text have a font of their own, but no number format, fill, lines, alignment or protection.", nameof(change));
        Formattable("formatCells");
        var cell = Checked(new RangeRef(row, column, row, column));
        var runs = HasFormula(row, column) ? [] : TextRuns(row, column);
        if (runs.Count == 0)
        {
            Format(cell, change);
            return;
        }
        var end = Math.Min((long)start + length, runs.Sum(run => (long)run.Text.Length));
        if (start >= end || change.Parts == FormatParts.None)
            return;
        if (start == 0)
            Restyle(cell, index => Workbook.Styles.EnsureChanged(index, change));
        PutRuns(row, column, Pieces(runs, start, (int)(end - start), run => [run with { Font = Workbook.Styles.WithChange(run.Font, change) }]));
    }

    /// <summary>Changes the font of some characters of the text of a cell by its name ("B3").</summary>
    /// <inheritdoc cref="FormatText(int, int, int, int, FormatChange)"/>
    public void FormatText(string cell, int start, int length, FormatChange change)
    {
        var at = CellRef.Parse(cell);
        FormatText(at.Row, at.Column, start, length, change);
    }

    /// <summary>
    /// Puts characters in the place of others in a cell's text, as typing in the cell does: all others keep their fonts, and
    /// the new ones have that of the first they replace or, where they replace none, of the one before them. Refused for a
    /// cell with a formula or a value other than a text.
    /// </summary>
    /// <param name="start">Where the new characters go, from 0.</param>
    /// <param name="length">How many characters they replace.</param>
    public void ReplaceText(int row, int column, int start, int length, string text)
    {
        ArgumentNullException.ThrowIfNull(text);
        var runs = TextRuns(row, column);
        if (HasFormula(row, column) || runs.Count == 0 && !this[row, column].IsEmpty)
            throw new InvalidOperationException($"{new CellRef(row, column)} holds no text that could be changed in part.");
        var all = runs.Sum(run => run.Text.Length);
        ArgumentOutOfRangeException.ThrowIfNegative(start);
        ArgumentOutOfRangeException.ThrowIfNegative(length);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(start, all);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(length, all - start);
        if (runs.Count == 0)
        {
            SetValue(row, column, text);
            return;
        }
        SetTextRuns(row, column, Replaced(runs, start, length, text));
    }

    /// <summary>The pieces with characters in the place of others, in the font of the first they replace or of the one before them.</summary>
    static List<RichTextRun> Replaced(IReadOnlyList<RichTextRun> runs, int start, int length, string text)
    {
        // The font of the new characters.
        var (font, at) = (runs[0].Font, 0);
        foreach (var run in runs)
        {
            if (at < start || at == start && length > 0)
                font = run.Font;
            at += run.Text.Length;
            if (length > 0 ? at > start : at >= start)
                break;
        }
        var placed = false;
        return Pieces(runs, start, length, run =>
        {
            var piece = placed ? [] : new[] { new RichTextRun(text, font) };
            placed = true;
            return piece;
        });
    }

    /// <summary>Puts characters in the place of others in the text of a cell by its name ("B3").</summary>
    /// <inheritdoc cref="ReplaceText(int, int, int, int, string)"/>
    public void ReplaceText(string cell, int start, int length, string text)
    {
        var at = CellRef.Parse(cell);
        ReplaceText(at.Row, at.Column, start, length, text);
    }

    /// <summary>The pieces with those of some characters changed; with no characters, the change is asked once for the place itself.</summary>
    static List<RichTextRun> Pieces(IReadOnlyList<RichTextRun> runs, int start, int length, Func<RichTextRun, IEnumerable<RichTextRun>> change)
    {
        var (made, at, asked) = (new List<RichTextRun>(), 0, false);
        foreach (var run in runs)
        {
            var (first, last) = (Math.Clamp(start - at, 0, run.Text.Length), Math.Clamp(start + length - at, 0, run.Text.Length));
            if (first > 0)
                made.Add(run with { Text = run.Text[..first] });
            at += run.Text.Length;
            if (last > first || length == 0 && !asked && at >= start)
            {
                made.AddRange(change(run with { Text = run.Text[first..last] }));
                asked = true;
            }
            if (last < run.Text.Length)
                made.Add(run with { Text = run.Text[last..] });
        }
        return made;
    }

    /// <summary>The cells of a range whose texts have pieces in fonts of their own.</summary>
    internal List<(int Row, int Column, IReadOnlyList<RichTextRun> Runs)> RichTexts(RangeRef range)
    {
        Load();
        var found = new List<(int, int, IReadOnlyList<RichTextRun>)>();
        for (var r = range.Row; r <= Math.Min(range.LastRow, Cells.RowCount - 1); r++)
        {
            if (Cells.Row(r) is not { Count: > 0 } row)
                continue;
            var at = row.Find(range.Column);
            for (var i = at < 0 ? ~at : at; i < row.Count && row.Cells[i].Column <= range.LastColumn; i++)
            {
                if (row.Cells[i].TextItem is RichText && !row.Cells[i].HasFormula)
                    found.Add((r, row.Cells[i].Column, TextRuns(r, row.Cells[i].Column)));
            }
        }
        return found;
    }

    /// <summary>Gives a cell that has the text already its pieces.</summary>
    void PutRuns(int row, int column, IReadOnlyList<RichTextRun> runs)
    {
        Edited();
        var former = RichText(row, column);
        ref var cell = ref Cells.Edit(row, column);
        cell.SetText(Strings.RichText.Of(runs, Workbook.Styles.CellFormat(cell.Style).Font, MainNamespace, former));
        Refit(row, row);
    }
}
