using System.Xml.Linq;

namespace FreeSlate.Xlsx;

// Where the window of the sheet is scrolled to.
public sealed partial class Worksheet
{
    /// <summary>
    /// The first cell of the part of the window that scrolls: the one in its upper left corner, behind rows and columns that are frozen or split off.
    /// </summary>
    public CellRef Scrolled => ScrolledCell;

    /// <summary>
    /// Scrolls the sheet so that a cell stands in the upper left corner of the part of the window that scrolls. Rows and columns that are frozen stay where they are: a cell among them brings
    /// the first one behind them there.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">There is no such cell.</exception>
    public void ScrollTo(CellRef cell) => ScrollIn(FrontWindow, cell);

    internal void ScrollIn(int window, CellRef cell)
    {
        Check(cell.Row, cell.Column);
        if ((Pane(true, window) ?? Pane(false, window)) == null)
        {
            Workbook.Quietly(() => ChangeView(window, ReadView(ViewElementIn(window)) with { TopLeft = cell }));
            return;
        }
        var (rows, columns) = FrozenIn(window);
        var corner = new CellRef(Math.Max(cell.Row, rows), Math.Max(cell.Column, columns));
        if (corner == ScrolledIn(window))
            return;
        Workbook.Quietly(() => ChangeView(view => view.Elements().First(e => e.Name.LocalName == "pane").SetAttributeValue("topLeftCell", corner.ToString()), window: window));
    }

    /// <summary>
    /// Scrolls the panes of a divided window that lie above and to the left; a window that is not divided has none, and what is frozen is scrolled by nobody.
    /// </summary>
    internal void ScrollFirstPane(int window, CellRef cell)
    {
        Check(cell.Row, cell.Column);
        Workbook.Quietly(() => ChangeView(window, ViewIn(window) with { TopLeft = cell }));
    }

    /// <summary>The rows and columns whose first ones the window shows in the panes above and to the left; 0 for a window that is not divided there.</summary>
    internal (int Rows, int Columns) DividedIn(int window)
    {
        if (IsFrozenIn(window))
            return FrozenIn(window);
        var (down, across) = SplitPixelsIn(window);
        var first = ViewIn(window).TopLeft;
        var (rows, columns) = (0, 0);
        for (var height = 0.0; height + 0.5 < down && first.Row + rows < Grid.Rows; rows++)
            height += RowsHeight(first.Row + rows, first.Row + rows + 1);
        for (var width = 0.0; width + 0.5 < across && first.Column + columns < Grid.Columns; columns++)
            width += IsColumnHidden(first.Column + columns) ? 0 : ColumnPixels(first.Column + columns);
        return (rows, columns);
    }

    /// <summary>Whether rows or columns are frozen.</summary>
    internal bool IsFrozenIn(int window) => Pane(true, window) != null;
}
