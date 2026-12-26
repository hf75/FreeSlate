namespace FreeSlate.Mashup;

/// <summary>The functions that read data: texts and files as tables, and what the host of the formulas gives.</summary>
static class SourceLibrary
{
    public static void Add(LibraryBuilder to)
    {
        CsvSource.Add(to);
        XmlSource.Add(to);
        HtmlSource.Add(to);
        PageSource.Add(to);
        FileSource.Add(to);
        WorkbookSource.Add(to);
        PdfSource.Add(to);
        WebSource.Add(to);
        ConnectorSource.Add(to);
        ODataSource.Add(to);
        SqlFormula.Add(to);
    }
}
