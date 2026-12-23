namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    /// <summary>
    /// What Excel's AutoComplete offers for the beginning of a text typed into a cell: the one text among the cells filled without a gap above and below it that begins so, however it is capitalized;
    /// null where none does, or several different ones do. Numbers, dates and formulas are not offered.
    /// </summary>
    /// <param name="row">The cell's row, counted from zero.</param>
    /// <param name="column">The cell's column.</param>
    /// <param name="typed">What was typed so far.</param>
    public string? Completion(int row, int column, string typed)
    {
        ArgumentNullException.ThrowIfNull(typed);
        if (typed.Length == 0)
            return null;
        string? found = null;
        return Look(-1) && Look(1) ? found : null;

        // False where a second text begins alike.
        bool Look(int step)
        {
            for (var r = row + step; r >= 0 && r < Grid.Rows; r += step)
            {
                var value = this[r, column];
                if (value.IsEmpty && !HasFormula(r, column))
                    return true;
                if (!value.IsText || HasFormula(r, column) || value.Text is not { } text || !text.StartsWith(typed, StringComparison.OrdinalIgnoreCase))
                    continue;
                if (found != null && !string.Equals(found, text, StringComparison.OrdinalIgnoreCase))
                    return false;
                found ??= text;
            }
            return true;
        }
    }
}
