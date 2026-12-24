using System.Xml.Linq;
using FreeSlate.Xlsx;

namespace FreeSlate;

// Several sheets whose tabs are selected together, and whether the workbook's window shows at all.
public sealed partial class Workbook
{
    /// <summary>
    /// The sheets whose tabs are selected, in the order of the tabs: the one in front, and those that were selected with it. What a user of Excel types or formats goes to all of them at once, and all
    /// of them are printed.
    /// </summary>
    public IReadOnlyList<Worksheet> SelectedSheets
    {
        get
        {
            var front = ActiveSheet;
            return [.. sheets.Where(s => s == front || s is { Visibility: SheetVisibility.Visible, IsTabSelected: true })];
        }
    }

    /// <summary>Selects the tabs of sheets, and of no other.</summary>
    /// <param name="selected">The sheets, at least one.</param>
    /// <param name="front">The one of them that comes to the front; where none is given, the one that is there if it is among them, else the first.</param>
    /// <param name="window">The window whose tabs they are, by its place in <see cref="Windows"/>; the others keep theirs.</param>
    /// <exception cref="InvalidOperationException">One of the sheets is hidden.</exception>
    public void SelectSheets(IReadOnlyList<Worksheet> selected, Worksheet? front = null, int window = 0)
    {
        ArgumentNullException.ThrowIfNull(selected);
        var there = ActiveSheetIn(window);
        if (selected.Count == 0)
            throw new ArgumentException("There is always a sheet selected.", nameof(selected));
        foreach (var sheet in selected)
        {
            Check(sheet);
            if (sheet.Visibility != SheetVisibility.Visible)
                throw new InvalidOperationException("A hidden sheet cannot be selected.");
        }
        front ??= selected.Contains(there) ? there : selected[0];
        if (!selected.Contains(front))
            throw new ArgumentException("The sheet in front is one of those selected.", nameof(front));
        ToFront(window, front, selected);
    }

    /// <summary>Whether the window of the workbook shows. One that does not is open all the same, as Excel has it for the workbook that holds the user's own macros.</summary>
    public bool WindowShown
    {
        get => (string?)WindowElement?.Attribute("visibility") is not ("hidden" or "veryHidden");
        set
        {
            EnsureWindow().SetAttributeValue("visibility", value ? null : "hidden");
            Touched();
        }
    }
}
