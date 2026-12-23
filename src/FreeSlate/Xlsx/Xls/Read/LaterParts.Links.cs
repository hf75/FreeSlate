using System.Xml.Linq;
using FreeSlate.Opc;

namespace FreeSlate.Xlsx.Xls;

// Links to what other programs give, as DDE servers or as the objects of their files (OLE). The file lists them among the
// other workbooks: the path is the server's name and its topic, and the names are what it gives.
sealed partial class LaterParts
{
    static readonly XNamespace Compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006", Excel2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

    /// <summary>What a name of such a link says ([MS-XLS] 2.4.105 ExternName with 2.5.107 ExternOleDdeLink).</summary>
    readonly record struct ServerItem(string Name, int Marks, XElement? Values);

    /// <summary>Gives the links to other programs the parts they have in an .xlsx, in place of those of the workbooks they were taken for.</summary>
    void Servers()
    {
        var number = 0;
        for (var at = 0; at < globals.Count; at++)
        {
            if (globals[at].Type != Rt.SupBook)
                continue;
            var record = globals[at];
            record.Position = 2;
            var length = record.U16();
            // The workbook itself and add-ins have a mark instead of a path, and no number.
            if (length is 0x0401 or 0x3A01)
                continue;
            number++;
            // Paths of files are encoded, which their first character says.
            if (length is 0 or > 255 || record.XLUnicodeStringNoCch(length) is not { } path || path[0] == '\u0001' || path.IndexOf('\u0003') is not (> 0 and var split))
                continue;
            var items = new List<ServerItem>();
            for (; at + 1 < globals.Count && globals[at + 1].Type == Rt.ExternName; at++)
                items.Add(Item(globals[at + 1]));
            Replace($"/xl/externalLinks/externalLink{number}.xml", path[..split], path[(split + 1)..], items);
        }
    }

    ServerItem Item(BiffRecord record)
    {
        record.Position = 0;
        var marks = record.U16();
        record.Skip(4);
        var name = record.ShortXLUnicodeString();
        if (record.Remaining < 3)
            return new ServerItem(name, marks, null);
        // The values it gave last, row by row.
        var (columns, rows) = (record.U8() + 1, record.U16() + 1);
        var values = Element("values", ("rows", Unless(rows, 1)), ("cols", Unless(columns, 1)));
        for (var count = (long)rows * columns; count > 0; count--)
        {
            var (type, text) = record.U8() switch
            {
                1 => ((string?)null, Said(record.F64())),
                2 => ("str", Said(record.XLUnicodeString())),
                4 => ("b", Marked(record) != 0 ? "1" : "0"),
                0x10 => ("e", ((CellError)Marked(record)).Text()),
                _ => ("nil", Nothing(record)),
            };
            values.Add(With(Element("value", ("t", type)), new XElement(Main + "val", text)));
        }
        return new ServerItem(name, marks, values);

        static int Marked(BiffRecord record)
        {
            var value = record.U8();
            record.Skip(7);
            return value;
        }

        static string Nothing(BiffRecord record)
        {
            record.Skip(8);
            return "";
        }
    }

    /// <summary>Writes a link's part anew: the server's name and topic with its items, or the object of a file that the part names as another workbook is named.</summary>
    void Replace(string part, string server, string topic, List<ServerItem> items)
    {
        if (!package.Exists(part))
            return;
        var relationships = OpcPackage.RelationshipsPart(part);
        var objects = items.Exists(i => (i.Marks & 0x10) != 0);
        // Links to objects of files name the file as a relationship, servers have none.
        if (!objects)
        {
            var list = Element("ddeItems");
            foreach (var item in items)
                list.Add(With(Item("ddeItem", item, ("ole", Bit(item.Marks, 8))), item.Values));
            package.Remove(relationships);
            Write(part, With(Element("ddeLink", ("ddeService", server), ("ddeTopic", topic)), items.Count == 0 ? null : list));
            return;
        }
        var links = package.ReadXml(relationships);
        foreach (var link in links.Root!.Elements())
        {
            link.SetAttributeValue("Type", Office + "/oleObject");
            link.SetAttributeValue("Target", XlsxParts.Address(topic));
        }
        package.Replace(relationships, PackageParts.Bytes(links));
        var given = Element("oleItems");
        foreach (var item in items)
        {
            var plain = Item("oleItem", item, ("icon", Bit(item.Marks, 0x8000)));
            if (item.Values == null)
            {
                given.Add(plain);
                continue;
            }
            // Values are kept since Excel 2010, in an element of its own beside the one for others.
            var later = new XElement(Excel2010 + "oleItem", plain.Attributes(), new XElement(Excel2010 + "values", item.Values.Attributes(), item.Values.Elements()));
            given.Add(new XElement(Compatibility + "AlternateContent", new XAttribute(XNamespace.Xmlns + "mc", Compatibility.NamespaceName),
                new XElement(Compatibility + "Choice", new XAttribute(XNamespace.Xmlns + "x14", Excel2010.NamespaceName), new XAttribute("Requires", "x14"), later),
                new XElement(Compatibility + "Fallback", plain)));
        }
        Write(part, With(Element("oleLink", ("progId", server)), new XAttribute(XNamespace.Xmlns + "r", Office), new XAttribute(Relations + "id", "rId1"), given));

        static XElement Item(string kind, ServerItem item, (string, object?) more) =>
            Element(kind, ("name", item.Name), more, ("advise", Bit(item.Marks, 2)), ("preferPic", Bit(item.Marks, 4)));
        void Write(string part, XElement link) => package.Replace(part, Bytes(With(Element("externalLink"), link)));
    }
}
