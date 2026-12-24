using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

public sealed partial class Workbook
{
    /// <summary>Whether the menus of filters show dates as a tree of years, months and days (Excel's option "Group dates in the AutoFilter menu"), as they do at first.</summary>
    public bool GroupsFilterDates
    {
        get => SheetSections.Flag(WindowElement, "autoFilterDateGrouping", true);
        set
        {
            SheetSections.Flag(EnsureWindow(), "autoFilterDateGrouping", value, true);
            Touched();
        }
    }
}
