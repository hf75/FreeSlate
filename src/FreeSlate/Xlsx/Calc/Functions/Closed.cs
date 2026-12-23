namespace FreeSlate.Xlsx.Calc;

// What functions refuse to do with the cells of another workbook, of which only values are kept.
static partial class Functions
{
    /// <summary>
    /// The functions that need the cells themselves and not only their values, with what they give for those of a workbook
    /// that is closed (measured with formulas of every function that takes a range): all others work with the kept values.
    /// </summary>
    static void RegisterClosed()
    {
        foreach (var name in (ReadOnlySpan<string>)["SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS", "OFFSET", "DAVERAGE", "DCOUNT", "DCOUNTA", "DGET", "DMAX",
                     "DMIN", "DPRODUCT", "DSTDEV", "DSTDEVP", "DSUM", "DVAR", "DVARP"])
            Refuse(name, CellError.Value);
        foreach (var name in (ReadOnlySpan<string>)["CELL", "PHONETIC", "ISFORMULA", "FORMULATEXT", "SHEET", "SHEETS"])
            Refuse(name, CellError.NotAvailable);
        Refuse("GETPIVOTDATA", CellError.Reference);
    }

    static void Refuse(string name, CellError error)
    {
        var function = all[name];
        if (function.Call is not { } call)
            return;
        function.Call = (ref Args a) =>
        {
            for (var i = a.E.TakesAnyBook ? a.Count : 0; i < a.Count; i++)
            {
                if (a.Has(i) && a[i].IsReference && !ReferenceEquals(a[i].Reference.Sheet.Workbook, a.E.Book))
                    return Value.Fail(error);
            }
            return call(ref a);
        };
    }
}
