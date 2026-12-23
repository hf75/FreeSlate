using System.Runtime.CompilerServices;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// The Sort objects macros fill with keys before they sort.
public sealed partial class ExcelApplication
{
    readonly ConditionalWeakTable<object, SortPlan> sorts = new();
    readonly ConditionalWeakTable<Worksheet, SortPlan> filterSorts = new();

    /// <summary>The sort of a sheet's cells.</summary>
    internal SortPlan SortOf(Worksheet sheet) => sorts.GetValue(sheet, _ => new SheetSort(this, sheet));

    /// <summary>The sort of a table and of its filter.</summary>
    internal SortPlan SortOf(Table table) => sorts.GetValue(table, _ => new TableSort(this, table));

    /// <summary>The sort of a sheet's filter.</summary>
    internal SortPlan FilterSortOf(Worksheet sheet) => filterSorts.GetValue(sheet, _ => new FilterSort(this, sheet));

    /// <summary>The filter of the sheet was turned off: the next one has no keys.</summary>
    internal void ForgetFilterSort(Worksheet sheet) => filterSorts.Remove(sheet);

    /// <summary>The delimiters Range.TextToColumns was told last, in the order of its arguments (the last a character of one's own), and whether several count as one: what a call leaves out is as it was then, and tabs count until somebody says otherwise (measured).</summary>
    internal (bool Consecutive, bool Tab, bool Semicolon, bool Comma, bool Space, bool Other, string Own, int Qualifier) Delimiters { get; set; } = (false, true, false, false, false, false, "", 1);
}
