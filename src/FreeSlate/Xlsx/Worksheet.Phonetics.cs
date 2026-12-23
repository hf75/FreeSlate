using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

// Phonetic guides (furigana): small letters over the characters of a text that say how they are read. They belong to the
// text and go where it goes; whether a cell shows them is a mark of the cell, its row or its column. Formatting a part of a
// text keeps them, a new text has none (measured with an Excel that edits no East Asian language, which keeps them in the
// file, shows none, and whose Range.Phonetics is nothing).
public sealed partial class Worksheet
{
    /// <summary>The phonetic guides of a cell's text; null for a cell whose text has none.</summary>
    public PhoneticGuide? Phonetic(int row, int column)
    {
        Load();
        return RichText(row, column) is { } text ? PhoneticGuide.Of(text, Workbook.Styles.Fonts) : null;
    }

    /// <summary>The phonetic guides of the text of a cell by its name ("B3").</summary>
    public PhoneticGuide? Phonetic(string cell) => CellRef.Parse(cell) is var at ? Phonetic(at.Row, at.Column) : null;

    /// <summary>
    /// Gives a cell's text phonetic guides in the place of those it has, or none (null). Whether the cell shows them is said
    /// by <see cref="ShowPhonetic(RangeRef, bool)"/>. Refused for a cell with a formula or a value other than a text.
    /// </summary>
    public void SetPhonetic(int row, int column, PhoneticGuide? guide)
    {
        Formattable("formatCells");
        Checked(new RangeRef(row, column, row, column));
        ref readonly var cell = ref Cells.Find(row, column);
        if (Unsafe.IsNullRef(in cell) || cell.HasFormula || cell.TextItem is not { } text)
            throw new InvalidOperationException($"{new CellRef(row, column)} holds no text that could have phonetic guides.");
        var made = PhoneticGuide.With(text, guide, MainNamespace, Workbook.Styles.EnsureFont);
        Edited();
        Cells.Edit(row, column).SetText(made);
        Refit(row, row);
    }

    /// <summary>Gives the text of a cell by its name ("B3") phonetic guides, or none (null).</summary>
    /// <inheritdoc cref="SetPhonetic(int, int, PhoneticGuide?)"/>
    public void SetPhonetic(string cell, PhoneticGuide? guide)
    {
        var at = CellRef.Parse(cell);
        SetPhonetic(at.Row, at.Column, guide);
    }

    /// <summary>Whether a cell shows the phonetic guides its text has: as it is marked itself, or as its row or column is where the sheet does not have the cell.</summary>
    public bool ShowsPhonetic(int row, int column)
    {
        Load();
        Check(row, column);
        if (!Unsafe.IsNullRef(in Cells.Find(row, column)))
            return Extras.TryGetValue(Grid.Key(row, column), out var extra) && extra.Phonetic;
        return Cells.Row(row) is { } own && (own.Flags & RowFlags.Phonetic) != 0 || ColumnList.Read(this)[column].Phonetic;
    }

    /// <summary>Whether a cell by its name ("B3") shows the phonetic guides its text has.</summary>
    public bool ShowsPhonetic(string cell) => CellRef.Parse(cell) is var at && ShowsPhonetic(at.Row, at.Column);

    /// <summary>
    /// Has the cells of a range show the phonetic guides of their texts, or no longer (Excel's Range.Phonetics.Visible).
    /// Whole columns and rows are marked themselves; of other ranges the cells the sheet has.
    /// </summary>
    public void ShowPhonetic(RangeRef range, bool shown = true)
    {
        Formattable("formatCells");
        Checked(range);
        Edited();
        var (columns, rows) = (range.IsWholeColumns, range.IsWholeRows);
        if (columns)
        {
            var list = ColumnList.Read(this);
            list.Change(range.Column, range.LastColumn, look => look with { Phonetic = shown });
            list.Write();
        }
        for (var r = range.Row; r <= (rows && !columns ? range.LastRow : Math.Min(range.LastRow, Cells.RowCount - 1)); r++)
        {
            if (rows && !columns)
            {
                var own = Cells.EnsureRow(r);
                own.Flags = shown ? own.Flags | RowFlags.Phonetic : own.Flags & ~RowFlags.Phonetic;
                if (own.IsBlank)
                {
                    Cells.Drop(r);
                    continue;
                }
            }
            if (Cells.Row(r) is not { Count: > 0 } line)
                continue;
            var marked = new List<int>();
            for (var i = line.Find(range.Column) is var at && at < 0 ? ~at : at; i < line.Count && line.Cells[i].Column <= range.LastColumn; i++)
            {
                if ((Extras.TryGetValue(Grid.Key(r, line.Cells[i].Column), out var extra) && extra.Phonetic) != shown)
                    marked.Add(line.Cells[i].Column);
            }
            foreach (var column in marked)
            {
                var key = Grid.Key(r, column);
                var mark = (Extras.TryGetValue(key, out var had) ? had : new CellExtra()) with { Phonetic = shown };
                ref var cell = ref Cells.Edit(r, column);
                if (mark.IsEmpty)
                {
                    Extras.Remove(key);
                    cell.Flags &= ~CellFlags.Extra;
                }
                else
                {
                    Extras[key] = mark;
                    cell.Flags |= CellFlags.Extra;
                }
            }
        }
        if (Workbook.DrawsPhonetics)
            Refit(range.Row, Math.Min(range.LastRow, Cells.RowCount - 1));
    }

    /// <summary>Has the cells of one or more ranges ("A1:C3", "B:B", "2:4") show the phonetic guides of their texts, or no longer.</summary>
    public void ShowPhonetic(string ranges, bool shown = true)
    {
        foreach (var range in Ranges(ranges))
            ShowPhonetic(range, shown);
    }
}
