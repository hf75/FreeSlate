using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Workbook.PublishObjects: the parts of the workbook that are published as pages of the web (<see cref="Workbook.PublishedParts"/>).</summary>
sealed class PublishObjectsObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<PublishObjectsObject>("PublishObjects", t =>
    {
        // They have no names, only places (measured: asked for by the name of the file they raise 1004, where there are none at all 9).
        t.Collection("PublishObject", o => o.Book.PublishedParts.Count, (o, index) => o.Book.PublishedParts is not { Count: > 0 } parts ? throw ExcelErrors.OutOfRange()
            : index.Kind != VbaKind.String && index.ToInt32() is >= 1 and var place && place <= parts.Count ? new PublishObjectObject(parts[place - 1]) : throw ExcelErrors.Failed());
        t.Method("Add(SourceType As XlSourceType, Filename As String, [Sheet], [Source], [HtmlType], [DivID], [Title]) As PublishObject", (o, a) => o.Add(a));
        t.Method("Delete", o =>
        {
            foreach (var part in o.Book.PublishedParts)
                part.Delete();
        });
        t.Method("Publish", (o, a) =>
        {
            foreach (var part in o.Book.PublishedParts.Where(p => p.IsThere))
                o.Excel.Publish(a, part, false);
        });
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    /// <summary>Only what stands still is published since Excel 2007, and charts only where they are sheets of their own (measured).</summary>
    PublishObjectObject Add(VbaArguments a)
    {
        // An object in the place of a text is refused as any other text that names nothing (measured).
        string Said(int i) => !a.Has(i) ? "" : a[i].AsObject == null ? a[i].ToText() : throw ExcelErrors.Failed();
        var (kind, name) = ((PublishedKind)a[0].ToInt32(), Said(2));
        var sheet = name.Length > 0 ? Book.Sheets.FirstOrDefault(s => string.Equals(s.Name, name, StringComparison.OrdinalIgnoreCase)) : Book.ActiveSheet;
        if (sheet == null || a.Whole(4, 0) != 0 || Said(1).Length == 0)
            throw ExcelErrors.Failed();
        // The folder has to be there, not the page (measured).
        if (!Excel.HasFolderOf(ExcelApplication.PathOf(a, Said(1))))
            throw ExcelErrors.Failed();
        try
        {
            return new PublishObjectObject(PublishedPart.Add(sheet, kind, ExcelApplication.PathOf(a, Said(1)), Said(3), Said(5), Said(6), Path.GetFileNameWithoutExtension(Excel.NameOf(Book))));
        }
        catch (Exception e) when (e is InvalidOperationException or ArgumentException)
        {
            throw ExcelErrors.Failed(e.Message);
        }
    }
}

/// <summary>One of them.</summary>
sealed class PublishObjectObject(PublishedPart part) : SheetPart(part.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<PublishObjectObject>("PublishObject", t =>
    {
        t.Get("SourceType As XlSourceType", o => (int)o.Part.Kind);
        t.Get("Sheet As String", o => o.Part.Sheet.Name);
        t.Get("Source As String", o => o.Part.Source);
        t.Get("DivID As String", o => o.Part.Id);
        t.Property("HtmlType As XlHtmlType", _ => 0, (_, value) =>
        {
            if (value.ToInt32() != 0)
                throw ExcelErrors.Failed("Excel publishes only pages that stand still.");
        });
        t.Property("Title As String", o => o.Part.Title, (o, value) => o.Part.Title = value.ToText());
        t.Property("Filename As String", o => o.Part.FileName, (o, value) => o.Part.FileName = value.ToText());
        t.Property("AutoRepublish As Boolean", o => o.Part.Republishes, (o, value) => o.Part.Republishes = value.ToBoolean());
        t.Method("Publish([Create])", (o, a) => o.Excel.Publish(a, o.Part, a.Flag(0, false)));
        t.Method("Delete", o => o.Part.Delete());
        t.Inherits(Shared);
    });

    PublishedPart Part => Exists && part.Exists ? part : throw ExcelErrors.Gone();

    public override VbaType Type => Described;

    public override VbaObject? Parent => new WorkbookObject(Book);
}
