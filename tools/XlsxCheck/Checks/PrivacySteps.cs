using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>Saving without the names of the people who worked on a workbook.</summary>
public sealed class PrivacySteps : SmallSteps
{
    public override string Name => "privacy";

    static readonly string[] people = ["Ann Author", "Lea Last", "Max Manager", "Cora Company", "Nick Note", "Cal Comment", "Rob Reply", "Pam Pivot", "secret-folder"];

    public override void Run(string folder)
    {
        var file = Named();
        Is("the names are in the file", string.Join(", ", people), string.Join(", ", people.Where(p => Says(file, p))));

        var book = Workbook.Open(file);
        Is("off by itself", false, book.RemovesPersonalInformation);
        book.History.Begin("privacy");
        book.RemovesPersonalInformation = true;
        var saved = Bytes(book);
        Is("no name is left", "", string.Join(", ", people.Where(p => Says(saved, p))));
        Is("the setting is kept", true, Workbook.Open(saved).RemovesPersonalInformation);
        Is("nor in an OpenDocument spreadsheet", "", string.Join(", ", people.Where(p => Says(book.ToArray(WorkbookFormat.OpenDocument), p))));
        var old = book.ToArray(WorkbookFormat.Excel97);
        Is("nor in a file of Excel 97", "", string.Join(", ", people.Where(p => old.AsSpan().IndexOf(Encoding.Latin1.GetBytes(p)) >= 0 || old.AsSpan().IndexOf(Encoding.Unicode.GetBytes(p)) >= 0)));
        Is("the opened workbook keeps the names", ("Ann Author", "Nick Note", "Cal Comment"), (book.Properties.Author, book.Sheets[0].Note(0, 0)!.Author, book.Sheets[0].Comment("A2")!.Author));

        var again = Workbook.Open(saved);
        Is("properties without one", (null, null, null, "A title"), (again.Properties.Author, again.Properties.Manager, again.Properties.Company, again.Properties.Title));
        Is("a note's author", ("Author", "Somebody said: look here"), (again.Sheets[0].Note(0, 0)!.Author, again.Sheets[0].Note(0, 0)!.Text));
        Is("the comments stand", ("first", 2), (again.Sheets[0].Comment("A2")!.Text, again.Sheets[0].Comment("A2")!.Comments.Count));
        Is("saved again as before", true, Bytes(again).AsSpan().Length > 0 && people.All(p => !Says(Bytes(again), p)));

        book.History.Undo();
        Is("undone", false, book.RemovesPersonalInformation);
        Is("and the names are saved again", string.Join(", ", people), string.Join(", ", people.Where(p => Says(Bytes(book), p))));
        book.History.Redo();
        Is("done again", "", string.Join(", ", people.Where(p => Says(Bytes(book), p))));
    }

    /// <summary>A workbook that names somebody in every place this is about.</summary>
    static byte[] Named()
    {
        var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        sheet.SetNote("A1", "Somebody said: look here", "Nick Note");
        sheet.AddComment("A2", "first", "Cal Comment");
        sheet.Comment("A2")!.Reply("second", "Rob Reply");
        sheet["C1"] = "k";
        sheet["D1"] = "v";
        sheet["C2"] = "a";
        sheet["D2"] = 1;
        book.SetProperties(new DocumentProperties { Title = "A title", Author = "Ann Author", Manager = "Max Manager", Company = "Cora Company" });
        using var stream = new MemoryStream();
        stream.Write(Bytes(book));
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Update, true))
        {
            Change(zip, "docProps/core.xml", "</dc:creator>", "</dc:creator><cp:lastModifiedBy>Lea Last</cp:lastModifiedBy>");
            Change(zip, "xl/workbook.xml", "<sheets>",
                "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice Requires=\"x15\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\">"
                + "<x15ac:absPath url=\"C:\\secret-folder\\\" xmlns:x15ac=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac\"/></mc:Choice></mc:AlternateContent><sheets>");
            Change(zip, "xl/_rels/workbook.xml.rels", "</Relationships>",
                "<Relationship Id=\"rIdCache\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition\" Target=\"pivotCache/pivotCacheDefinition1.xml\"/></Relationships>");
            Change(zip, "[Content_Types].xml", "</Types>", "<Override PartName=\"/xl/pivotCache/pivotCacheDefinition1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml\"/></Types>");
            using var cache = new StreamWriter(zip.CreateEntry("xl/pivotCache/pivotCacheDefinition1.xml").Open());
            cache.Write("<pivotCacheDefinition xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" saveData=\"0\" refreshOnLoad=\"1\" refreshedBy=\"Pam Pivot\"><cacheSource type=\"worksheet\"><worksheetSource ref=\"C1:D2\" sheet=\"Data\"/></cacheSource><cacheFields count=\"0\"/></pivotCacheDefinition>");
        }
        return stream.ToArray();
    }

    static void Change(ZipArchive zip, string name, string from, string to)
    {
        var entry = zip.GetEntry(name) ?? throw new InvalidOperationException($"{name} is not there");
        string text;
        using (var reader = new StreamReader(entry.Open()))
            text = reader.ReadToEnd();
        entry.Delete();
        if (!text.Contains(from, StringComparison.Ordinal))
            throw new InvalidOperationException($"{name} has no {from}");
        using var writer = new StreamWriter(zip.CreateEntry(name).Open(), new UTF8Encoding(false));
        writer.Write(text.Replace(from, to, StringComparison.Ordinal));
    }

    static byte[] Bytes(Workbook book)
    {
        using var stream = new MemoryStream();
        book.Save(stream);
        return stream.ToArray();
    }

    /// <summary>Whether any part of a file has a text.</summary>
    static bool Says(byte[] file, string text)
    {
        using var zip = new ZipArchive(new MemoryStream(file));
        return zip.Entries.Any(e =>
        {
            using var reader = new StreamReader(e.Open());
            return reader.ReadToEnd().Contains(text, StringComparison.Ordinal);
        });
    }
}
