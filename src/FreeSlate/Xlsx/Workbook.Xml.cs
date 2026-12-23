using FreeSlate.Xlsx;

namespace FreeSlate;

// XML maps (Xlsx/XmlMaps.cs).
public sealed partial class Workbook
{
    XmlMaps? xmlMaps;

    /// <summary>The XML maps: schemas whose elements are bound to cells and columns of tables.</summary>
    public XmlMaps XmlMaps => xmlMaps ??= new XmlMaps(this);

    /// <summary>
    /// A new workbook of an XML document, as Excel opens one as a table (Workbooks.OpenXML): see
    /// <see cref="Worksheet.ImportXml(string, string)"/>.
    /// </summary>
    /// <param name="xml">The text of the document.</param>
    /// <param name="culture">The language of the new workbook's names.</param>
    public static Workbook FromXml(string xml, Culture? culture = null)
    {
        var book = Create();
        if (culture != null)
            book.Culture = culture;
        book.Sheets[0].ImportXml("A1", xml);
        return book;
    }
}
