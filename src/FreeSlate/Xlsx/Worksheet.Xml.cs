using FreeSlate.Xlsx.XmlData;

namespace FreeSlate.Xlsx;

// Cells bound to XML maps.
public sealed partial class Worksheet
{
    /// <summary>What a cell, or the column of the table it stands in, takes of XML documents; null where it is bound to no map.</summary>
    public XmlBinding? XmlBinding(string cell) => XmlBindings.At(this, CellRef.Parse(cell))?.Told(Workbook);

    /// <summary>
    /// Binds a cell to an element or attribute of a map's schema (Excel's XPath.SetValue): an import puts its value there. In a
    /// table the whole column is bound. The cell takes the number format of the type where it has none of its own.
    /// </summary>
    /// <param name="cell">The cell, or any cell of a table's column.</param>
    /// <param name="map">The map whose schema it is.</param>
    /// <param name="xpath">The path from the root element ("/orders/order/@no").</param>
    /// <param name="repeating">Whether a cell outside of a table is to become one of a single column, for an element that comes more than once.</param>
    /// <param name="namespaces">What the prefixes of the path stand for ("xmlns:s='urn:shop'"); those of <see cref="XmlMaps.Namespaces"/> where not given.</param>
    /// <exception cref="InvalidOperationException">The schema has no such element, or it is bound already; the sheet is protected.</exception>
    public void BindXml(string cell, XmlMap map, string xpath, bool repeating = false, string? namespaces = null)
    {
        ArgumentNullException.ThrowIfNull(map);
        ArgumentNullException.ThrowIfNull(xpath);
        XmlBindings.Bind(this, CellRef.Parse(cell), map, xpath, repeating, namespaces);
    }

    /// <summary>Takes the binding of a cell or of the table column it stands in away; what it holds stays.</summary>
    public void UnbindXml(string cell)
    {
        if (XmlBindings.At(this, CellRef.Parse(cell)) is { } bound)
            XmlBindings.Release(this, b => b == bound);
    }

    /// <summary>
    /// Imports an XML document no map is there for yet (Excel's XmlImport with a destination): a map is made of what the
    /// document shows. Where an element repeats, its values become a table with a column for each; else they stand in a row.
    /// </summary>
    /// <param name="destination">The first cell of the table.</param>
    /// <param name="xml">The text of the document.</param>
    /// <returns>The new map, by which a newer document is imported to the same place.</returns>
    /// <exception cref="FormatException">The text is no XML, or has a document type (DTD).</exception>
    /// <exception cref="InvalidOperationException">The cells are not empty, or the sheet is protected.</exception>
    public XmlMap ImportXml(string destination, string xml) => XmlImporter.New(this, CellRef.Parse(destination), XmlText.Read(xml)).Map;
}
