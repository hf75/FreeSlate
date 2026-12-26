using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.XmlData;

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

    /// <summary>
    /// A new workbook of an XML document of any kind laid out flat, as Excel opens one without a schema (Workbooks.Open): the root element's name
    /// in A1, the paths of the elements and attributes in the second row, and beneath them a row for each element that comes several times.
    /// What comes once is said again in every row that belongs to it; for a number a second column (/path/#agg) has it once, for sums to be
    /// right. Elements that come several times and have several rows of their own are numbered (/path/#id).
    /// </summary>
    /// <param name="xml">The text of the document.</param>
    /// <param name="sheetName">What the sheet is called; Excel takes the name of the file.</param>
    /// <param name="culture">The language numbers may be written in besides XML's own way.</param>
    /// <exception cref="FormatException">The text is no XML, or XML that is not read: with a document type, or nested too deep.</exception>
    /// <exception cref="InvalidDataException">The document has more rows or columns than a sheet.</exception>
    public static Workbook FlattenXml(string xml, string sheetName = "Sheet1", Culture? culture = null) => FlattenXml(XmlText.Read(xml), sheetName, culture);

    internal static Workbook FlattenXml(XElement root, string sheetName, Culture? culture)
    {
        var book = Create(sheetName);
        if (culture != null)
            book.Culture = culture;
        XmlFlattener.Lay(book.Sheets[0], root);
        return book;
    }
}
