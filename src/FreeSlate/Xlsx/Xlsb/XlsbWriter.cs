namespace FreeSlate.Xlsx.Xlsb;

/// <summary>Writes workbooks as binary ones of Excel 2007 on (.xlsb).</summary>
static class XlsbWriter
{
    public static byte[] Write(Workbook book) => throw new NotSupportedException("Binary workbooks (.xlsb) are read, not written.");
}
