using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>
/// XML maps from a program: a document that is imported and written again is the same, what cannot be exported says why, a file is UTF-8 without a mark, and
/// schemas that go in circles or are made to grow come to an end.
/// </summary>
sealed class XmlSteps : SmallSteps
{
    public override string Name => "xml";

    public override void Run(string folder)
    {
        var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        var map = book.XmlMaps.Add("<list><title>Fruit</title><row no='1'><name>Apples</name><sum>12.5</sum></row><row no='2'><name>Pears &amp; plums</name><sum>7</sum></row></list>");
        Is("nothing is bound yet", false, map.IsExportable);
        sheet.BindXml("A1", map, "/list/title");
        sheet.BindXml("A3", map, "/list/row/@no", repeating: true);
        var table = sheet.Tables.First();
        table.Resize("A3:C4");
        sheet.BindXml("B3", map, "/list/row/name");
        sheet.BindXml("C3", map, "/list/row/sum");
        const string List = "<list><title>Fruit</title><row no=\"1\"><name>Apples</name><sum>12.5</sum></row><row no=\"2\"><name>Pears &amp; plums</name><sum>7</sum></row></list>";
        map.Import(List);
        Is("it can be written", (true, (string?)null), (map.IsExportable, map.ExportProblem));
        var text = map.Export(out var fits);
        Is("it fits its schema", true, fits);
        Is("the same document", true, XNode.DeepEquals(XElement.Parse(List), Bare(XElement.Parse(text))));
        var file = map.ExportFile(out _);
        Is("a file in UTF-8", "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n<list", Encoding.UTF8.GetString(file)[..62]);
        sheet.Enter("C4", "much");
        map.Export(out fits);
        Is("a text for a number does not fit", false, fits);
        // The workbook written and read again exports the same.
        var again = Workbook.Open(book.ToArray());
        Is("after saving", map.Export(out _), again.XmlMaps[0].Export(out _));

        const string plain = "<shop><sale><what>Pens</what><on>2026-01-31</on></sale><sale><what>Ink</what><on>2026-02-01</on></sale></shop>";
        var opened = Workbook.FromXml(plain);
        Is("a document opened as a table", true, XNode.DeepEquals(Bare(XElement.Parse(plain)), Bare(XElement.Parse(opened.XmlMaps[0].Export(out fits)))) && fits);
        var nested = book.XmlMaps.Add("<shops><shop><name>A</name><day><sum>1</sum></day><day><sum>2</sum></day></shop><shop><name>B</name></shop></shops>");
        sheet.BindXml("F3", nested, "/shops/shop/day/sum", repeating: true);
        Is("a list in a list", "/shops/shop/day/sum is in a list within a list.", nested.ExportProblem);
        Refused<InvalidOperationException>("and is not written", () => nested.Export(out _));

        // A schema whose groups name each other, and one whose types hold themselves.
        const string Head = "<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema'>";
        var circles = book.XmlMaps.Add(Head + "<xs:element name='r'><xs:complexType><xs:group ref='a'/></xs:complexType></xs:element>"
            + "<xs:group name='a'><xs:sequence><xs:group ref='b'/><xs:group ref='b'/><xs:element name='s' type='xs:int'/></xs:sequence></xs:group>"
            + "<xs:group name='b'><xs:sequence><xs:group ref='a'/><xs:group ref='a'/></xs:sequence></xs:group></xs:schema>");
        Is("groups in circles end", false, circles.IsExportable);
        var deep = book.XmlMaps.Add(Head + "<xs:element name='r' type='T'/><xs:complexType name='T'><xs:sequence><xs:element name='r' type='T' minOccurs='0'/><xs:element name='s' type='xs:int'/></xs:sequence></xs:complexType></xs:schema>");
        sheet.BindXml("H1", deep, "/r/r/r/r/s");
        sheet.Enter("H1", "5");
        Is("a type within itself", "<r><r><r><r><s>5</s></r></r></r></r>", Bare(XElement.Parse(deep.Export(out _))).ToString(SaveOptions.DisableFormatting));
    }

    /// <summary>A document without the blanks and the declarations between its elements.</summary>
    static XElement Bare(XElement element) => new(element.Name, element.Attributes().Where(a => !a.IsNamespaceDeclaration),
        element.HasElements ? element.Elements().Select(Bare) : element.Value);
}
