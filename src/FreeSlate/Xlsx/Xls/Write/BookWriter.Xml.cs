using System.Text;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Xls;

// XML in a workbook: the maps of Excel 2003, by which cells and tables take their contents from XML and give it back, and
// what programs keep in the file for themselves (custom XML).
sealed partial class BookWriter
{
    XElement? maps;
    bool mapsRead;

    /// <summary>The XML maps of the workbook with their schemas; null for none.</summary>
    XElement? XmlMaps
    {
        get
        {
            if (!mapsRead)
                maps = Related(book.Part, "xmlMaps") is { } part ? Root(part) : null;
            mapsRead = true;
            return maps;
        }
    }

    /// <summary>
    /// The XML maps in a stream of their own ([MS-XLS] 2.1.7.22): the same elements, but in no namespace, and without the
    /// numbers of connections, which name their maps themselves in this format.
    /// </summary>
    byte[]? MapStream()
    {
        if (XmlMaps is not { } root)
            return null;
        var copy = new XElement(root);
        var space = copy.Name.Namespace;
        foreach (var element in copy.DescendantsAndSelf().Where(e => e.Name.Namespace == space).ToList())
            element.Name = element.Name.LocalName;
        copy.Attributes().Where(a => a.IsNamespaceDeclaration && a.Value == space.NamespaceName).Remove();
        foreach (var binding in copy.Elements("Map").Elements("DataBinding"))
            binding.SetAttributeValue("ConnectionID", null);
        return Encoding.UTF8.GetBytes(copy.ToString(SaveOptions.DisableFormatting) + "\r\n");
    }

    /// <summary>
    /// What programs keep in the workbook as XML, the queries of Power Query among it ([MS-OSHARED] 2.3.6): of each part the
    /// XML itself and what is said of it, in a storage named after its number.
    /// </summary>
    void CustomXml(CompoundStorage file)
    {
        CompoundStorage? store = null;
        foreach (var relationship in book.Package.Relationships(book.Part))
        {
            if (relationship.External || !relationship.Type.EndsWith("/customXml", StringComparison.Ordinal) || !Exists(relationship.Target)
                || Related(relationship.Target, "customXmlProps") is not { } properties || Root(properties) is not { } root
                || !Guid.TryParse((string?)root.Attributes().FirstOrDefault(a => a.Name.LocalName == "itemID"), out var id))
                continue;
            store ??= file.Add(new CompoundStorage("MsoDataStore"));
            var name = StorageName(id);
            if (store.Storages.Any(s => s.Name == name))
                continue;
            var item = store.Add(new CompoundStorage(name));
            item.Set("Item", Bytes(relationship.Target));
            item.Set("Properties", Bytes(properties));
        }
    }

    /// <summary>
    /// The name of a storage for a number: its 16 bytes as Base64 has them. Names of storages do not tell capital letters
    /// from small ones, so that the small letters from g on and the figures have other characters: from À on in their order,
    /// + and / after them, and a to f become 0 to 5 (as measured on files of Excel).
    /// </summary>
    static string StorageName(Guid id) => string.Create(24, Convert.ToBase64String(id.ToByteArray()), (name, text) =>
    {
        for (var i = 0; i < name.Length; i++)
        {
            name[i] = text[i] switch
            {
                >= 'a' and <= 'f' and var c => (char)(c - 'a' + '0'),
                >= 'g' and <= 'z' and var c => (char)(c - 'g' + 0xC0),
                >= '0' and <= '9' and var c => (char)(c - '0' + 0xD4),
                '+' => '\u00DE',
                '/' => '\u00DF',
                var c => c,
            };
        }
    });

    sealed partial class SheetRecords
    {
        /// <summary>The kinds of data of XML schemas in the order of their numbers from 0x2101 on ([MS-XLS] 2.5.113, lfxidt).</summary>
        static readonly string[] XmlKinds =
        [
            "anyType", "anyURI", "base64Binary", "boolean", "byte", "date", "dateTime", "gDay", "decimal", "double", "duration", "ENTITIES", "ENTITY", "float", "hexBinary", "ID", "IDREF",
            "IDREFS", "int", "integer", "language", "long", "gMonth", "gMonthDay", "Name", "NCName", "negativeInteger", "NMTOKEN", "NMTOKENS", "nonNegativeInteger", "nonPositiveInteger",
            "normalizedString", "NOTATION", "positiveInteger", "QName", "short", "string", "time", "token", "unsignedByte", "unsignedInt", "unsignedLong", "unsignedShort", "gYear", "gYearMonth",
        ];

        /// <summary>The number of the kind of data an XML map gives a cell; a text where the kind is none it knows.</summary>
        static int XmlKind(XElement? mapping) => Array.IndexOf(XmlKinds, Text(mapping, "xmlDataType")) is >= 0 and var kind ? 0x2101 + kind : 0x2125;

        /// <summary>What of an XML map a column or a cell shows: the map's number and the path of the element ([MS-XLS] 2.5.120 Feat11XMap).</summary>
        void Mapped(XElement? mapping, bool single) =>
            Output.U16(1).I32(single ? 6 : 2).I32(Whole(mapping, "mapId") ?? 0).Text(Cut(XString.Decode(Text(mapping, "xpath") ?? ""), 31_999));

        /// <summary>
        /// The single cells XML maps fill: each is a table of one cell, without headers ([MS-XLS] 2.5.266, fSingleCell), and has
        /// of the later records only the first, which says nothing (measured).
        /// </summary>
        IEnumerable<(XElement Markup, RangeRef Range)> MappedCells()
        {
            if (sheet.Part == null || owner.Related(sheet.Part, "tableSingleCells") is not { } part || owner.Root(part) is not { } root)
                yield break;
            foreach (var cell in Children(root, "singleXmlCell"))
            {
                if (RangeRef.TryParse(Text(cell, "r") ?? "", out var range) && range.IsSingleCell && Within(range) == range && Child(Child(cell, "xmlCellPr"), "xmlPr") != null)
                    yield return (cell, range);
            }
        }

        void MappedCell(XElement cell, in RangeRef range)
        {
            var number = Whole(cell, "id", 1) ?? 1;
            var (named, mapping) = (Child(cell, "xmlCellPr"), Child(Child(cell, "xmlCellPr"), "xmlPr"));
            Output.BeginFuture(Rt.Feature11, range, Rt.ContinueFrt11).U16(5).U8(0).U32(0).U16(1).U32(0).U16(0);
            Ref8(Output, range);
            Output.I32(2).I32(number).I32(0).I32(0).I32(0).I32(64).U16(0x77A1).U16(0).I32(0x00DF_0A00).Zeros(16 + 16);
            var text = number.ToString(System.Globalization.CultureInfo.InvariantCulture);
            Output.Text("Table" + text).U16(1).Text(text);
            Output.I32(Whole(named, "id", 1) ?? 1).I32(0).I32(XmlKind(mapping)).I32(0).I32(0).I32(-1).I32(4).I32(0).I32(-1).Text(Cut(XString.Decode(Text(named, "uniqueName") ?? text), 255));
            Mapped(mapping, true);
            Output.End();
            Output.BeginFuture(Rt.List12).U16(0).I32(number);
            for (var i = 0; i < 3; i++)
                Output.I32(0).I32(-1);
            Output.Zeros(12).End();
        }
    }
}
