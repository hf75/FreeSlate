using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// The XML programs keep in a workbook, by the engine's own members and by macros: what is added is found again in every format of workbooks, undone and done again. What Excel says of the parts and their nodes is in
/// questions/vba/macrorest.
/// </summary>
public sealed class CustomXmlSteps : SmallSteps
{
    public override string Name => "custom-xml";

    public override void Run(string folder)
    {
        foreach (var steps in new[] { Parts, Formats, Undone, Damaged, ByMacros, Hidden })
        {
            try
            {
                steps();
            }
            catch (Exception e)
            {
                Is("the steps go through", "", e.ToString());
            }
        }
    }

    void Parts()
    {
        var book = Workbook.Create();
        Is("a new workbook has none", 0, book.CustomXml.Count);
        var order = book.CustomXml.Add("<order xmlns='urn:orders' no='7'><item>Tea</item></order>", "urn:orders");
        var plain = book.CustomXml.Add(new XDocument(new XElement("notes", new XElement("note", "a < b"))));
        Is("two are there", "2: urn:orders, ", $"{book.CustomXml.Count}: {string.Join(", ", book.CustomXml.Select(p => p.Namespace))}");
        Is("the XML", "<order xmlns=\"urn:orders\" no=\"7\"><item>Tea</item></order>", order.Xml);
        Is("found by its number", true, book.CustomXml.Find(order.Id.ToLowerInvariant()) == order);
        Is("found by its namespace", "1 1 0", $"{book.CustomXml.FindByNamespace("urn:orders").Count} {book.CustomXml.FindByNamespace("").Count} {book.CustomXml.FindByNamespace("urn:none").Count}");
        var document = plain.Document;
        document.Root!.Add(new XElement("note", "second"));
        plain.Document = document;
        Is("changed as a document", "<notes><note>a &lt; b</note><note>second</note></notes>", plain.Xml);
        order.Schemas = ["urn:orders", "urn:more"];
        Is("its schemas", "urn:orders urn:more", string.Join(' ', order.Schemas));
        Refused<FormatException>("text that is no XML", () => book.CustomXml.Add("<a>"));
        Refused<FormatException>("a document type", () => book.CustomXml.Add("<!DOCTYPE a [<!ENTITY b 'c'>]><a>&b;</a>"));
        Refused<FormatException>("elements too deep", () => book.CustomXml.Add(string.Concat(Enumerable.Repeat("<a>", 5000)) + string.Concat(Enumerable.Repeat("</a>", 5000))));
        order.Delete();
        Is("one is left", "1 False", $"{book.CustomXml.Count} {order.Exists}");
        Refused<InvalidOperationException>("deleted twice", order.Delete);
    }

    void Formats()
    {
        foreach (var format in new[] { WorkbookFormat.OpenXml, WorkbookFormat.Binary, WorkbookFormat.Excel97 })
        {
            var book = Workbook.Create();
            var part = book.CustomXml.Add("<a xmlns='urn:a'>\u00E4\u20AC</a>", "urn:a");
            book.CustomXml.Add("<b/>");
            using var again = Workbook.Open(book.ToArray(format));
            Is($"{format} keeps them", $"2 <a xmlns=\"urn:a\">\u00E4\u20AC</a> {part.Id} urn:a", $"{again.CustomXml.Count} {again.CustomXml.Find(part.Id)?.Xml} {again.CustomXml.Find(part.Id)?.Id} {string.Join(' ', again.CustomXml.Find(part.Id)?.Schemas ?? [])}");
        }
    }

    void Undone()
    {
        var book = Workbook.Create();
        var part = book.CustomXml.Add("<a>1</a>");
        book.History.Begin();
        part.Xml = "<a>2</a>";
        var second = book.CustomXml.Add("<b/>");
        book.History.Undo();
        Is("undone", "1 <a>1</a> False", $"{book.CustomXml.Count} {part.Xml} {second.Exists}");
        book.History.Redo();
        Is("done again", "2 <a>2</a>", $"{book.CustomXml.Count} {part.Xml}");
        book.History.Begin();
        part.Delete();
        Is("deleted", 1, book.CustomXml.Count);
        book.History.Undo();
        Is("there again", $"2 <a>2</a> {part.Id}", $"{book.CustomXml.Count} {book.CustomXml[0].Xml} {book.CustomXml[0].Id}");
    }

    void Damaged()
    {
        var book = Workbook.Create();
        book.CustomXml.Add("<a>1</a>");
        book.Package.Replace("/customXml/item1.xml", "<a><b>"u8.ToArray());
        Is("damaged XML says nothing", "1 ''", $"{book.CustomXml.Count} '{book.CustomXml[0].Xml}'");
        book.Package.Replace("/customXml/itemProps1.xml", "none"u8.ToArray());
        Is("a part whose number is damaged gets another", 38, book.CustomXml[0].Id.Length);
        book.CustomXml[0].Xml = "<c/>";
        Is("it can be written anew", "<c/>", book.CustomXml[0].Xml);
    }

    void ByMacros()
    {
        var host = new MacroWorkbook.Host(new DateTime(2024, 3, 15));
        host.Disk.CreateFolder(@"C:\Work");
        Write(host, @"C:\Work\in.xml", "<list><item id='1'>one</item></list>");
        Write(host, @"C:\Work\in.xsd", "<xs:schema xmlns:xs='http://www.w3.org/2001/XMLSchema' targetNamespace='urn:in'/>");
        var excel = new ExcelApplication(host);
        var book = Workbook.Create();
        book.AddMacros().Add(VbaModuleKind.Standard, "Module1", """"
            Function Fill()
                Dim p As CustomXMLPart, i As Long
                Set p = ThisWorkbook.CustomXMLParts.Add
                p.Load "C:\Work\in.xml"
                For i = 2 To 2000
                    p.DocumentElement.AppendChildNode "item", "", msoCustomXMLNodeElement, "n" & i
                    p.DocumentElement.LastChild.AppendChildNode "id", "", msoCustomXMLNodeAttribute, CStr(i)
                Next
                Fill = p.SelectNodes("//item[@id > 1990]").Count & p.SelectSingleNode("//item[@id=1234]").Text
            End Function
            Function Again()
                Again = ThisWorkbook.CustomXMLParts(4).DocumentElement.ChildNodes.Count
            End Function
            Function Schemas()
                Dim s As New CustomXMLSchemaCollection, p As CustomXMLPart
                s.Add "urn:in", "In", "C:\Work\in.xsd"
                Set p = ThisWorkbook.CustomXMLParts.Add("<in xmlns='urn:in'/>", s)
                Schemas = s.Count & s(1).Location & " " & p.SchemaCollection(1).Location
            End Function
            Function Cover()
                With ThisWorkbook.CustomXMLParts(3)
                    .SelectSingleNode("//*[local-name()='CompanyFax']").Text = "12"
                    Cover = .XML
                End With
            End Function
            """");
        book.FileName = @"C:\Work\Book.xlsm";
        excel.Open(book);
        excel.EnableMacros(book);
        string Run(string macro) => excel.RunAsync(macro).AsTask().GetAwaiter().GetResult().ToText();
        book.History.Begin();
        Is("a list is filled node by node", "10n1234", Run("Fill"));
        Is("the engine sees it", "2000 item", $"{book.CustomXml[0].Document.Root!.Elements().Count()} {book.CustomXml[0].Document.Root!.Elements().Last().Name}");
        book.History.Undo();
        Is("what the macro did is undone", 0, book.CustomXml.Count);
        book.History.Redo();
        Is("and done again", "2000", Run("Again"));
        using var again = Workbook.Open(book.ToArray());
        Is("the file has it", "2000", again.CustomXml[0].Document.Root!.Elements().Count().ToString(System.Globalization.CultureInfo.InvariantCulture));
        Is("a schema from a file", @"1C:\Work\in.xsd C:\Work\in.xsd", Run("Schemas"));
        Is("what a cover page says", true, Run("Cover").Contains("<CompanyFax>12</CompanyFax>", StringComparison.Ordinal));
        Is("is a part of the file then", "{55AF091B-3C7A-41E3-B477-F2FDAA23CFDA}", book.CustomXml.FindByNamespace("http://schemas.microsoft.com/office/2006/coverPageProps").FirstOrDefault()?.Id);
    }

    static void Write(MacroWorkbook.Host host, string path, string text)
    {
        using var stream = host.Disk.Open(path, FileMode.Create, FileAccess.Write);
        stream.Write(System.Text.Encoding.UTF8.GetBytes(text));
    }

    void Hidden()
    {
        var book = Workbook.Create();
        book.Queries.Add("Numbers", "{1..3}");
        Is("the queries are not among them", 0, book.CustomXml.Count);
        book.CustomXml.Add("<a/>");
        Is("a part beside them is", "1 1", $"{book.CustomXml.Count} {book.Queries.Count}");
    }
}
