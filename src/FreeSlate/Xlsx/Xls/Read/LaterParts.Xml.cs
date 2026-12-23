using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx.Xls;

// XML in a workbook: the maps of Excel 2003, by which cells and tables take their contents from XML and give it back, and
// what programs keep in the file for themselves.
sealed partial class LaterParts
{
    /// <summary>The connections the XML maps take their data by, by the numbers of the maps.</summary>
    readonly Dictionary<int, int> mapConnections = [];

    /// <summary>
    /// The XML maps, which stand in a stream of their own ([MS-XLS] 2.1.7.22): the elements of the package's part, but in no
    /// namespace. A map does not name its connection here; the connection names the map.
    /// </summary>
    void XmlMaps()
    {
        if (file.Stream("XML") is not { Length: > 0 } bytes)
            return;
        using var input = new MemoryStream(bytes, writable: false);
        var root = XDocument.Load(input, LoadOptions.PreserveWhitespace).Root!;
        if (root.Name != "MapInfo")
            return;
        var maps = root.Elements("Map").ToList();
        foreach (var map in maps)
        {
            var name = (string?)map.Attribute("Name");
            if (map.Element("DataBinding") is not { } binding || connections.Find(c => name != null && string.Equals(c.User, name, StringComparison.OrdinalIgnoreCase)) is not { } connection)
                continue;
            binding.SetAttributeValue("ConnectionID", connection.Number);
            if (int.TryParse((string?)map.Attribute("ID"), out var number))
                mapConnections[number] = connection.Number;
        }
        foreach (var element in maps.Concat(maps.Elements("DataBinding")).Concat(root.Elements("Schema")).Append(root).ToList())
            element.Name = Main + element.Name.LocalName;
        const string part = "/xl/xmlMaps.xml";
        package.Replace(part, PackageParts.Bytes(new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), root)));
        SheetParts.Relate(package, BookPart, part, Office + "/xmlMaps");
    }

    /// <summary>The connection the map takes its data by that a column or a cell names; 0 for none.</summary>
    int ConnectionOf(XElement mapping) => mapConnections.GetValueOrDefault((int?)mapping.Attribute("mapId") ?? 0);

    /// <summary>
    /// What programs keep in the workbook as XML, the queries of Power Query among it ([MS-OSHARED] 2.3.6): the XML itself and
    /// what is said of it, in a storage for each.
    /// </summary>
    void CustomXml()
    {
        var number = 0;
        foreach (var item in file.Storage("MsoDataStore")?.Storages ?? [])
        {
            if (item.Stream("Item") is not { } data || item.Stream("Properties") is not { } properties || !IsXml(data) || !IsXml(properties))
                continue;
            var (part, about) = ($"/customXml/item{Said(++number)}.xml", $"/customXml/itemProps{Said(number)}.xml");
            package.Replace(part, data);
            SheetParts.Relate(package, BookPart, part, Office + "/customXml");
            SheetParts.Add(package, part, about, properties, Office + "/customXmlProps", "application/vnd.openxmlformats-officedocument.customXmlProperties+xml");
        }

        static bool IsXml(byte[] data)
        {
            try
            {
                using var input = new MemoryStream(data, writable: false);
                XDocument.Load(input);
                return true;
            }
            catch (System.Xml.XmlException)
            {
                return false;
            }
        }
    }
}
