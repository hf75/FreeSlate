namespace FreeSlate.Xlsx.Xls;

sealed partial class XlsxParts
{
    sealed partial class XlsxSheet
    {
        // The places of a drawing in pixels of a screen of 96 dots per inch, as Excel counts the anchors of its shapes.

        int[]? columnEdges;

        /// <summary>The left edge of a column in pixels.</summary>
        int ColumnLeft(int column)
        {
            if (columnEdges == null)
            {
                columnEdges = new int[257];
                var font = owner.styles.Normal;
                var digit = owner.fonts.Measurer.Font(font.Name, font.Size, font.Bold, font.Italic).DigitWidth;
                int Pixels(int width) => (int)Math.Truncate((width + Math.Truncate(128.0 / digit)) / 256 * digit);
                var standard = Pixels(DefaultWidth() is >= 0 and var width ? width : ComputedWidth());
                var widths = new int[256];
                System.Array.Fill(widths, standard);
                foreach (var c in sheet.Columns)
                {
                    for (var i = c.First; i <= Math.Min(c.Last, 255); i++)
                        widths[i] = c.Hidden ? 0 : c.Width >= 0 ? Pixels(c.Width) : standard;
                }
                for (var i = 0; i < 256; i++)
                    columnEdges[i + 1] = columnEdges[i] + widths[i];
            }
            return columnEdges[Math.Clamp(column, 0, 256)];
        }

        int ColumnWide(int column) => ColumnLeft(Math.Min(column, 255) + 1) - ColumnLeft(Math.Min(column, 255));

        List<(int Row, long Top, int Height)>? rowEdges;

        static int RowPixels(int height) => (int)Math.Round(height / 15.0, MidpointRounding.AwayFromZero);

        /// <summary>The top edge of a row in pixels, and how high it is. Of rows Excel fits to their contents counts the height the file tells.</summary>
        (long Top, int Height) RowPlace(int row)
        {
            if (rowEdges == null)
            {
                rowEdges = [];
                long top = 0;
                var next = 0;
                foreach (var (number, own) in sheet.Rows.OrderBy(r => r.Key))
                {
                    var height = own.Hidden ? 0 : own.Height >= 0 ? RowPixels(own.Height) : StandardRow;
                    if (height == StandardRow)
                        continue;
                    top += (long)(number - next) * StandardRow;
                    rowEdges.Add((number, top, height));
                    top += height;
                    next = number + 1;
                }
            }
            // The last row of a height of its own that is not below the one asked for.
            int low = 0, high = rowEdges.Count - 1, found = -1;
            while (low <= high)
            {
                var middle = (low + high) / 2;
                if (rowEdges[middle].Row <= row)
                    (found, low) = (middle, middle + 1);
                else
                    high = middle - 1;
            }
            if (found < 0)
                return ((long)row * StandardRow, StandardRow);
            var before = rowEdges[found];
            return before.Row == row ? (before.Top, before.Height) : (before.Top + before.Height + (long)(row - before.Row - 1) * StandardRow, StandardRow);
        }

        int StandardRow => sheet.DefaultRowHidden ? 0 : RowPixels(DefaultRow);
    }
}
