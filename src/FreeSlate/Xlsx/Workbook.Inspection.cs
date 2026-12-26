using FreeSlate.Xlsx;

namespace FreeSlate
{
    public sealed partial class Workbook
    {
        /// <summary>
        /// How much of a kind the workbook holds that is not seen at a glance (File &gt; Info &gt; Inspect Workbook): parts with data of one's own, headers and footers,
        /// hidden rows and columns with something in them, hidden sheets, or hidden objects.
        /// </summary>
        public int CountUnseen(UnseenContent kind) => Inspection.Count(this, kind).Sum();

        /// <summary>Takes out what <see cref="CountUnseen"/> counts: hidden rows, columns, sheets and objects are deleted, not shown. How much was taken out.</summary>
        /// <exception cref="InvalidOperationException">The protection of a sheet or of the workbook forbids it: nothing is taken out then.</exception>
        public int RemoveUnseen(UnseenContent kind) => Whole(() => Inspection.Remove(this, kind));
    }
}

namespace FreeSlate.Xlsx
{
    /// <summary>What a workbook can hold that is not seen at a glance, and that is looked for before it is given away (<see cref="Workbook.CountUnseen"/>).</summary>
    public enum UnseenContent
    {
        /// <summary>Parts with data in XML (<see cref="Workbook.CustomXml"/>).</summary>
        CustomXml,
        /// <summary>Headers and footers of printed pages: one for each sheet that has a header, one for each that has a footer.</summary>
        HeadersAndFooters,
        /// <summary>Hidden rows and hidden columns that hold something.</summary>
        HiddenLines,
        HiddenSheets,
        /// <summary>Drawings, pictures and other objects of the sheets that are hidden.</summary>
        HiddenObjects,
    }

    /// <summary>Finds what is not seen, and takes it out.</summary>
    static class Inspection
    {
        /// <summary>How much there is of a kind: of headers and then of footers, of rows and then of columns, else of the whole.</summary>
        public static int[] Count(Workbook book, UnseenContent kind) => kind switch
        {
            UnseenContent.CustomXml => [book.CustomXml.Count],
            UnseenContent.HeadersAndFooters => [book.Sheets.Count(s => Headed(s.PageSetup)), book.Sheets.Count(s => Footed(s.PageSetup))],
            UnseenContent.HiddenLines => [book.Sheets.Sum(s => Rows(s).Count), book.Sheets.Sum(s => Columns(s).Count)],
            UnseenContent.HiddenSheets => [book.Sheets.Count(s => s.Visibility != SheetVisibility.Visible)],
            UnseenContent.HiddenObjects => [book.Sheets.Sum(s => Objects(s).Count)],
            _ => throw new ArgumentOutOfRangeException(nameof(kind)),
        };

        static bool Headed(PageSetup page) => (page.Header.ToString() + page.EvenHeader + page.FirstHeader).Length > 0;

        static bool Footed(PageSetup page) => (page.Footer.ToString() + page.EvenFooter + page.FirstFooter).Length > 0;

        static List<int> Rows(Worksheet sheet) => sheet.HasCells ? [.. sheet.FilledCells().Select(c => c.Row).Distinct().Where(sheet.IsRowHidden).Order()] : [];

        static List<int> Columns(Worksheet sheet) => sheet.HasCells ? [.. sheet.FilledCells().Select(c => c.Column).Distinct().Where(sheet.IsColumnHidden).Order()] : [];

        static List<SheetDrawing> Objects(Worksheet sheet) => [.. sheet.Drawings.Where(d => d.Hidden)];

        public static int Remove(Workbook book, UnseenContent kind)
        {
            var count = Count(book, kind).Sum();
            if (count == 0)
                return 0;
            switch (kind)
            {
                case UnseenContent.CustomXml:
                    foreach (var part in book.CustomXml.ToList())
                        part.Delete();
                    break;
                case UnseenContent.HiddenSheets:
                    foreach (var sheet in book.Sheets.Where(s => s.Visibility != SheetVisibility.Visible).ToList())
                        book.DeleteSheet(sheet);
                    break;
                default:
                    foreach (var sheet in book.Sheets)
                        Remove(sheet, kind);
                    break;
            }
            return count;
        }

        static void Remove(Worksheet sheet, UnseenContent kind)
        {
            switch (kind)
            {
                case UnseenContent.HeadersAndFooters when Headed(sheet.PageSetup) || Footed(sheet.PageSetup):
                    sheet.PageSetup = sheet.PageSetup with { Header = new(), Footer = new(), EvenHeader = new(), EvenFooter = new(), FirstHeader = new(), FirstFooter = new() };
                    break;
                case UnseenContent.HiddenLines:
                    foreach (var row in Rows(sheet).AsEnumerable().Reverse())
                        sheet.DeleteRows(row);
                    foreach (var column in Columns(sheet).AsEnumerable().Reverse())
                        sheet.DeleteColumns(column);
                    break;
                case UnseenContent.HiddenObjects:
                    foreach (var drawing in Objects(sheet))
                        drawing.Delete();
                    break;
            }
        }
    }
}
