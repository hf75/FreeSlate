namespace FreeSlate.Xlsx.Xls;

/// <summary>Writes workbooks as those of Excel 97 to 2003 (.xls).</summary>
static class XlsWriter
{
    public static byte[] Write(Workbook book, string? password, bool template) => throw new NotSupportedException("Workbooks of Excel 97 to 2003 (.xls) are read, not written.");
}
