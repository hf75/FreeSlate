using System.Xml;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx;

// What CELL and INFO ask of a sheet: the cell selected in its window, the cell the window begins with, the width of a
// column as Excel tells it in characters.
public sealed partial class Worksheet
{
    /// <summary>Gives a cell an alignment or a protection of its own (null keeps the one it has); the cell keeps everything else of its format.</summary>
    internal void SetLook(int row, int column, CellAlignment? alignment, CellProtection? protection)
    {
        Check(row, column);
        var index = FormatIndex(row, column);
        var styles = Workbook.Styles;
        var format = styles.EnsureCellFormat(index, styles.CellFormat(index).NumberFormatId, null, alignment, protection);
        Touch();
        ref var cell = ref Cells.Ensure(row, column);
        cell.Style = format;
        Refit(row, row);
    }

    /// <summary>
    /// The cell selected in the sheet's window and the cell at the window's top left, as the file keeps them; A1 where
    /// it says nothing. Of a window split in panes the selection of the active pane counts.
    /// </summary>
    internal (CellRef Selected, CellRef TopLeft) Viewed()
    {
        Load();
        var (selected, topLeft) = (default(CellRef), default(CellRef));
        foreach (var section in Sections)
        {
            if (section.Markup == null || section.Name != "sheetViews")
                continue;
            try
            {
                using var reader = XmlReader.Create(new StringReader(section.Markup), XmlOut.Fragment);
                string? active = null;
                var (found, chosen) = (false, false);
                while (reader.Read())
                {
                    if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "sheetView")
                        break;
                    if (reader.NodeType != XmlNodeType.Element)
                        continue;
                    switch (reader.LocalName)
                    {
                        case "sheetView":
                            if (CellRef.TryParse(reader.GetAttribute("topLeftCell"), out var corner))
                                topLeft = corner;
                            break;
                        case "pane":
                            active = reader.GetAttribute("activePane") ?? "topLeft";
                            break;
                        case "selection" when !chosen:
                            var pane = reader.GetAttribute("pane") ?? "topLeft";
                            if (CellRef.TryParse(reader.GetAttribute("activeCell"), out var cell) && (!found || pane == (active ?? "topLeft")))
                            {
                                selected = cell;
                                found = true;
                                chosen = pane == (active ?? "topLeft");
                            }
                            break;
                    }
                }
            }
            catch (XmlException)
            {
            }
            break;
        }
        return (selected, topLeft);
    }

    /// <summary>
    /// The width of a column as CELL("width") tells it: in characters of the default font's digits as Excel shows the
    /// width, rounded to a whole number, and whether the column has the width the sheet gives its columns.
    /// </summary>
    internal (int Characters, bool Default) ToldWidth(int column)
    {
        var font = Workbook.Styles.DefaultFont;
        var digit = Workbook.TextMeasurer.Font(font.Name, font.Size, font.Bold, font.Italic).DigitWidth;
        var pixels = ColumnPixels(column);
        // Excel shows a width in hundredths of characters: five pixels of margin and the digits, a narrow column in
        // parts of a digit and its margin.
        var characters = pixels >= digit + 5 ? (pixels - 5.0) / digit : pixels / (digit + 5.0);
        var shown = Math.Truncate(characters * 100 + 0.5) / 100;
        var run = Column(column);
        var standard = run is not { HasWidth: true } || run is { Hidden: false } && DefaultPixels() == pixels;
        return ((int)Math.Round(shown, MidpointRounding.AwayFromZero), standard);
    }

    /// <summary>The pixels of a column the sheet says nothing of.</summary>
    int DefaultPixels()
    {
        var font = Workbook.Styles.DefaultFont;
        var digit = Workbook.TextMeasurer.Font(font.Name, font.Size, font.Bold, font.Italic).DigitWidth;
        LoadColumns();
        return double.IsNaN(defaultWidth)
            ? ((baseWidth ?? Workbook.Culture.Words.ColumnDigits) * digit + 5 + 7) / 8 * 8
            : (int)Math.Truncate((256 * defaultWidth + Math.Truncate(128.0 / digit)) / 256 * digit);
    }
}
