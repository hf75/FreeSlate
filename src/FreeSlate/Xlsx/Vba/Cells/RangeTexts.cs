using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>What Range(Cell1, Cell2) names, of a sheet, of a range, or without either.</summary>
static class RangeTexts
{
    /// <summary>
    /// The cells: those a text names ("A1:B3", "A1,C3", "Total", "Sales[Amount]"), or the rectangle around two corners, texts or ranges. A range alone counts by
    /// what it holds, as a text (measured: Range(Range("A1")) is an error where A1 is empty).
    /// </summary>
    /// <param name="sheet">The sheet cells are on that a text names without one, and the only one there may be.</param>
    /// <param name="a">One or two arguments.</param>
    /// <param name="type">What the member is called for, to say in the error: "Worksheet".</param>
    /// <param name="anywhere">Whether the cells may be on another sheet, as where Range is called without an object.</param>
    /// <exception cref="VbaException">Error 1004: they name no cells, or some of another sheet.</exception>
    public static RangeObject Read(Worksheet sheet, VbaArguments a, string type, bool anywhere)
    {
        if (!a.Has(1))
            return Named(a[0].AsObject is { } held ? held.GetDefault() : a[0]);
        var first = Corner(a[0]);
        var last = Corner(a[1]);
        return first.Sheet == last.Sheet ? new RangeObject(first.Sheet, first.Area.Union(last.Area)) : throw Failed();

        RangeObject Corner(VbaValue value)
        {
            if (value.AsObject is RangeObject cells)
                return cells.Sheet == sheet || anywhere ? cells : throw Failed();
            var named = Named(value.AsObject is { } held ? held.GetDefault() : value);
            return named.HasSeveral ? throw Failed() : named;
        }

        RangeObject Named(VbaValue value)
        {
            if (value.IsArray || value.IsError || value.IsNull)
                throw Failed();
            return ExcelApplication.Of(sheet.Workbook).CellsOf(sheet, value.ToText()) is { } named && (anywhere || named.Sheet == sheet) ? named : throw Failed();
        }

        VbaException Failed() => ExcelErrors.ObjectFailed("Range", type);
    }
}
