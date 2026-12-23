namespace FreeSlate.Xlsx;

/// <summary>
/// A window of a workbook as its file keeps it: where it stands on the screen, how large it is and which bars it has. The program
/// that shows the workbook opens its windows by it; how a sheet is shown is the sheet's (<see cref="Worksheet.View"/>).
/// </summary>
public sealed record BookWindow
{
    /// <summary>The place of the window's upper left corner on the screen, in points; what lies left of or above the first screen is negative.</summary>
    public double Left { get; init; }
    public double Top { get; init; }

    /// <summary>The window's size in points.</summary>
    public double Width { get; init; } = 1425;
    public double Height { get; init; } = 774;

    /// <summary>Whether the window is minimized; that it is maximized no file says.</summary>
    public bool Minimized { get; init; }

    /// <summary>Whether the window shows; the workbook of one that does not is open all the same.</summary>
    public bool Shown { get; init; } = true;

    public bool HorizontalScrollBar { get; init; } = true;
    public bool VerticalScrollBar { get; init; } = true;

    /// <summary>Whether the window has the tabs of the sheets, and which part of its lower edge they take beside the scroll bar, 0 to 1.</summary>
    public bool Tabs { get; init; } = true;
    public double TabRatio { get; init; } = 0.6;
}
