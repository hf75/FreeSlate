namespace FreeSlate.Xlsx.Xls;

/// <summary>Writes workbooks as those of Excel 97 to 2003 (.xls).</summary>
static class XlsWriter
{
    /// <summary>The workbook as the bytes of an .xls file, or of a template (.xlt).</summary>
    /// <param name="book">The workbook.</param>
    /// <param name="password">A password the file is encrypted with; null for none.</param>
    /// <param name="template">Whether the file is a template: Excel opens a new workbook made from it.</param>
    public static byte[] Write(Workbook book, string? password, bool template) => new BookWriter(book, password, template).Write();
}
