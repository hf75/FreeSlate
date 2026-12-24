namespace FreeSlate.Xlsx;

/// <summary>How <see cref="FreeSlate.Workbook.ArrangeWindows"/> places the windows of a workbook.</summary>
public enum WindowArrangement
{
    /// <summary>In columns of windows one above the other: four are two by two; of five the first column has one and two others have two.</summary>
    Tiled,
    /// <summary>One above the other, each as wide as the room.</summary>
    Horizontal,
    /// <summary>Beside each other, each as high as the room.</summary>
    Vertical,
    /// <summary>One before the other, each a little lower and further to the right than the one behind it.</summary>
    Cascade,
}
