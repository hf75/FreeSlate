using System.Globalization;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Xls;

// What becomes of a file's names in a workbook with the larger sheets of today.
sealed partial class XlsReader
{
    /// <summary>
    /// Settles the names once all are read: whose they are, which go, which need another name (each rule measured with
    /// Excel 16, which saved the files as .xlsx).
    /// </summary>
    void SettleNames()
    {
        var last = new Dictionary<(string, int), XlsName>();
        foreach (var name in book.Names)
        {
            // A local name of BIFF5 is the sheet's that the list of sheets names; its own field says 1 in files of today's Excel.
            if (name.Owner is { Kind: 1 } owner && book.Sheets.FindIndex(s => s.Name.Equals(owner.Sheet, StringComparison.OrdinalIgnoreCase)) is var sheet and >= 0)
                name.Sheet = sheet + 1;
            // Excel 5.0 and 95 have no built-in name for the area of a filter: it goes under a hidden name in the user's language.
            if (Older && name.Hidden && !name.BuiltIn && SpelledBuiltIn(name.Name) is "_xlnm._FilterDatabase" and var filter)
                name.Name = filter;
            // The names that newer functions and the parameters of LAMBDA and LET have in the file, names used but never
            // defined and the procedures of modules (names without a formula) are none of the workbook's.
            name.Dropped |= name.Formula.Tokens.Length == 0 || name.Name.Length == 0
                            || name.Name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) || name.Name.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase);
            if (!name.Dropped && !name.Name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
                name.Name = Larger(name.Name);
            // The name of data fetched from elsewhere is hidden, whatever the file says.
            if (name.Sheet > 0 && name.Sheet <= book.Sheets.Count && book.Sheets[name.Sheet - 1].Queries.Contains(name.Name, StringComparer.OrdinalIgnoreCase))
                name.Hidden = true;
            // Of several names alike the last stays.
            if (name.Dropped)
                continue;
            if (last.TryGetValue((name.Name.ToUpperInvariant(), name.Sheet), out var before))
                before.Dropped = true;
            last[(name.Name.ToUpperInvariant(), name.Sheet)] = name;
        }
    }

    /// <summary>
    /// The name a name of the smaller sheets goes by in the larger ones: with an underscore before it where it is the
    /// address of a cell now (On2 becomes _On2, JB65536 _JB65536) or begins as the names do that Excel keeps to itself
    /// (_xlfn_SUMIFS becomes __xlfn_SUMIFS); one that is no name at all with underscores for what a name cannot have and
    /// a number before it (Print_Titles_3 1 becomes _1Print_Titles_3_1).
    /// </summary>
    static string Larger(string name)
    {
        if (CellRef.TryParse(name, out _) || name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase))
            return "_" + name;
        if (FormulaParser.IsName(name) || name.Length > 250)
            return name;
        var letters = name.ToCharArray();
        var changed = false;
        for (var i = 0; i < letters.Length; i++)
        {
            if (!char.IsLetterOrDigit(letters[i]) && !FormulaParser.IsName("_" + letters[i]))
                (letters[i], changed) = ('_', true);
        }
        return changed ? string.Create(CultureInfo.InvariantCulture, $"_1{new string(letters)}") : name;
    }
}
