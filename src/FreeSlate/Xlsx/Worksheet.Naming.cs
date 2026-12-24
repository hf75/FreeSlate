using System.Globalization;
using System.Text;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

// Names made of what stands in cells, and names listed in cells: the commands Create from Selection and Paste List.
public sealed partial class Worksheet
{
    /// <summary>
    /// Gives the rows and columns of a range the names that stand at its edges: with <paramref name="left"/> the cells of each row are named by the first cell of the row, with
    /// <paramref name="top"/> those of each column by its first cell. What a name cannot have becomes an underscore ("South 1" is South_1, measured), and one goes before a figure. The label in
    /// a corner names all the cells between the labels. Names there were are given the new cells.
    /// </summary>
    /// <returns>The names given; those of labels that make no name are left out.</returns>
    public IReadOnlyList<DefinedName> CreateNames(RangeRef range, bool top = false, bool left = false, bool bottom = false, bool right = false)
    {
        Checked(range);
        var cells = new RangeRef(range.Row + (top ? 1 : 0), range.Column + (left ? 1 : 0), range.LastRow - (bottom ? 1 : 0), range.LastColumn - (right ? 1 : 0));
        if (!(top || left || bottom || right) || cells.Rows < 1 || cells.Columns < 1)
            throw new InvalidOperationException("There are no cells beside the labels.");
        // Whole columns and rows are gone through as far as anything stands.
        var used = Extent(cells);
        var made = new List<DefinedName>();
        void Name(int row, int column, RangeRef named)
        {
            if (Label(row, column) is { } name)
                made.Add(Workbook.Names.Set(name, "=" + Absolute(named)));
        }
        for (var c = cells.Column; c <= used.LastColumn; c++)
        {
            var named = cells with { Column = c, LastColumn = c };
            if (top)
                Name(range.Row, c, named);
            if (bottom)
                Name(range.LastRow, c, named);
        }
        for (var r = cells.Row; r <= used.LastRow; r++)
        {
            var named = cells with { Row = r, LastRow = r };
            if (left)
                Name(r, range.Column, named);
            if (right)
                Name(r, range.LastColumn, named);
        }
        if (left && top)
            Name(range.Row, range.Column, cells);
        if (left && bottom)
            Name(range.LastRow, range.Column, cells);
        if (right && top)
            Name(range.Row, range.LastColumn, cells);
        if (right && bottom)
            Name(range.LastRow, range.LastColumn, cells);
        Workbook.Names.Latest([.. made]);
        return made;
    }

    /// <summary>A range as far as the sheet holds something in its rows and columns.</summary>
    RangeRef Extent(RangeRef range)
    {
        var (rows, columns) = (UsedRange?.LastRow ?? 0, UsedRange?.LastColumn ?? 0);
        return range with { LastRow = Math.Min(range.LastRow, Math.Max(range.Row, rows)), LastColumn = Math.Min(range.LastColumn, Math.Max(range.Column, columns)) };
    }

    /// <summary>The name the text of a cell makes; null where it holds none, or one no name can be made of.</summary>
    string? Label(int row, int column)
    {
        var text = Text(row, column).Trim();
        if (text.Length == 0 || this[row, column].Kind != ValueKind.Text)
            return null;
        var name = new StringBuilder(text.Length + 1);
        foreach (var c in text)
            name.Append(char.IsLetterOrDigit(c) || c is '_' or '.' or '\\' or '?' ? c : '_');
        if (!char.IsLetter(name[0]) && name[0] is not ('_' or '\\'))
            name.Insert(0, '_');
        if (name.Length > 255)
            name.Length = 255;
        // What would be a cell gets its line at the end: "A1_".
        if (!FormulaParser.IsName(name.ToString(), Workbook.Culture))
            name.Append('_');
        return FormulaParser.IsName(name.ToString(), Workbook.Culture) ? name.ToString() : null;
    }

    /// <summary>
    /// Writes the workbook's names from a cell down, in their order, and beside each what it stands for, as a text ("=Data!$B$3:$C$3"); names that are hidden are left out, and so are those of other
    /// sheets.
    /// </summary>
    /// <returns>The cells written; null where the workbook has no names.</returns>
    public RangeRef? ListNames(int row, int column)
    {
        Check(row, column);
        var names = Workbook.Names.Where(n => !n.Hidden && !n.IsBuiltIn && (n.Sheet == null || n.Sheet == this)).OrderBy(n => n.Name, Comparer<string>.Create(Workbook.Culture.Compare)).ToList();
        if (names.Count == 0)
            return null;
        var target = new RangeRef(row, column, row + names.Count - 1, column + 1);
        if (target.LastRow >= Grid.Rows || target.LastColumn >= Grid.Columns)
            throw new InvalidOperationException(Editing.Refusals.OffSheet);
        Editing.RangeEditor.Locked(this, target);
        for (var i = 0; i < names.Count; i++)
        {
            SetValue(row + i, column, names[i].Name);
            SetValue(row + i, column + 1, names[i].RefersToLocal(new CellRef(row + i, column + 1)));
        }
        return target;
    }
}
