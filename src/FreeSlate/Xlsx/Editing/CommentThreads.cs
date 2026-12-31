using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Threads of comments in the parts files keep them in: the sheet's threaded comments with who wrote each by the
/// workbook's list of persons, and for programs that know only notes a note at the cell with the thread's words, whose
/// author names the thread (tc={…}).
/// </summary>
static class CommentThreads
{
    static readonly XNamespace Threads = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";

    const string ThreadType = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
    const string PersonType = "http://schemas.microsoft.com/office/2017/10/relationships/person";

    static string? Part(Worksheet sheet) => sheet.Part == null ? null
        : sheet.Workbook.Package.Relationships(sheet.Part).FirstOrDefault(r => !r.External && r.Type == ThreadType && sheet.Workbook.Package.Exists(r.Target))?.Target;

    static IEnumerable<XElement> Comments(XDocument document) => document.Root!.Elements(Threads + "threadedComment");

    static bool Is(XElement comment, string attribute, string id) => string.Equals((string?)comment.Attribute(attribute), id, StringComparison.OrdinalIgnoreCase);

    /// <summary>The threads of a sheet by the id of their first comment, in the order of their cells.</summary>
    public static List<(string Id, CellRef Cell)> All(Worksheet sheet)
    {
        var threads = new List<(string Id, CellRef Cell)>();
        if (Part(sheet) is not { } part)
            return threads;
        foreach (var comment in Comments(sheet.Workbook.Package.ReadXml(part)))
        {
            if (comment.Attribute("parentId") == null && (string?)comment.Attribute("id") is { } id && CellRef.TryParse((string?)comment.Attribute("ref"), out var cell))
                threads.Add((id, cell));
        }
        threads.Sort((a, b) => a.Cell.CompareTo(b.Cell));
        return threads;
    }

    public static (CellRef Cell, List<CellComment> Comments, bool Resolved)? Read(Worksheet sheet, string id)
    {
        if (sheet.Index < 0 || Part(sheet) is not { } part)
            return null;
        var thread = Thread(sheet.Workbook.Package.ReadXml(part), id);
        if (thread.Count == 0 || !CellRef.TryParse((string?)thread[0].Attribute("ref"), out var cell))
            return null;
        var persons = Persons(sheet.Workbook);
        return (cell, thread.Select(c =>
        {
            var (name, provider, user) = persons.GetValueOrDefault((string?)c.Attribute("personId") ?? "", ("", null, null));
            return new CellComment(XString.Decode(c.Element(Threads + "text")?.Value ?? ""), name, Date((string?)c.Attribute("dT"))) { Id = (string?)c.Attribute("id") ?? "", Provider = provider, User = user };
        }).ToList(), (string?)thread[0].Attribute("done") is "1" or "true");
    }

    /// <summary>A thread's comments: the first one and its replies as they stand.</summary>
    static List<XElement> Thread(XDocument document, string id) => [.. Comments(document).Where(c => Is(c, "id", id)), .. Comments(document).Where(c => Is(c, "parentId", id))];

    static DateTime Date(string? text) => DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var date) ? date : default;

    static Dictionary<string, (string Name, string? Provider, string? User)> Persons(Workbook book)
    {
        var names = new Dictionary<string, (string, string?, string?)>(StringComparer.OrdinalIgnoreCase);
        foreach (var part in book.Package.Relationships(book.PartName).Where(r => !r.External && r.Type == PersonType && book.Package.Exists(r.Target)))
        {
            foreach (var person in book.Package.ReadXml(part.Target).Root!.Elements(Threads + "person"))
                names.TryAdd((string?)person.Attribute("id") ?? "", ((string?)person.Attribute("displayName") ?? "", (string?)person.Attribute("providerId"), (string?)person.Attribute("userId")));
        }
        return names;
    }

    /// <summary>The id of a person by the name comments are shown under; one not in the workbook's list yet is added.</summary>
    static string Person(Workbook book, string name)
    {
        var package = book.Package;
        if (Persons(book).FirstOrDefault(p => p.Value.Name == name).Key is { Length: > 0 } known)
            return known;
        var id = NewId();
        var person = new XElement(Threads + "person", new XAttribute("displayName", name), new XAttribute("id", id), new XAttribute("userId", name), new XAttribute("providerId", "None"));
        if (package.Relationships(book.PartName).FirstOrDefault(r => !r.External && r.Type == PersonType && package.Exists(r.Target)) is { } list)
        {
            var document = package.ReadXml(list.Target);
            document.Root!.Add(person);
            package.Replace(list.Target, PackageParts.Bytes(document));
        }
        else
        {
            var part = package.Exists("/xl/persons/person.xml") ? SheetParts.Free(package, "/xl/persons/person", ".xml") : "/xl/persons/person.xml";
            SheetParts.Add(package, book.PartName, part, PackageParts.Bytes(new XDocument(new XElement(Threads + "personList", person))), PersonType, "application/vnd.ms-excel.person+xml");
        }
        return id;
    }

    static string NewId() => Guid.NewGuid().ToString("B").ToUpperInvariant();

    static XElement Made(Workbook book, string cell, string text, string author, string id, string? parent) => new(Threads + "threadedComment",
        new XAttribute("ref", cell),
        new XAttribute("dT", (book.Clock?.Invoke() ?? DateTime.Now).ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.ff", CultureInfo.InvariantCulture)),
        new XAttribute("personId", Person(book, author)), new XAttribute("id", id), parent == null ? null : new XAttribute("parentId", parent), new XElement(Threads + "text", XString.Encode(Openable.Text(text))));

    /// <summary>Begins a thread at a cell and gives its id.</summary>
    public static string Begin(Worksheet sheet, CellRef cell, string text, string author)
    {
        if (sheet.Part == null)
            throw new InvalidOperationException($"The sheet {sheet.Name} has no part.");
        var (book, package) = (sheet.Workbook, sheet.Workbook.Package);
        var id = NewId();
        var made = Made(book, cell.ToString(), text, author, id, null);
        if (Part(sheet) is { } part)
        {
            var document = package.ReadXml(part);
            document.Root!.Add(made);
            package.Replace(part, PackageParts.Bytes(document));
        }
        else
        {
            SheetParts.Add(package, sheet.Part, SheetParts.Free(package, "/xl/threadedComments/threadedComment", ".xml"),
                PackageParts.Bytes(new XDocument(new XElement(Threads + "ThreadedComments", made))), ThreadType, "application/vnd.ms-excel.threadedcomments+xml");
        }
        CommentEdits.Put(sheet, cell, main => Words(main, [made]), "tc=" + id, null, null);
        return id;
    }

    /// <summary>What the note of a thread says: that it is one, and what was written.</summary>
    static XElement Words(XNamespace main, List<XElement> thread)
    {
        var words = new StringBuilder("[Threaded comment]\n\nThis cell has a thread of comments, which this program shows as a note. What is changed in the note is lost when a program that knows threads opens the workbook.\n");
        for (var i = 0; i < thread.Count; i++)
            words.Append(i == 0 ? "\nComment:\n    " : "\nReply:\n    ").Append(thread[i].Element(Threads + "text")?.Value);
        return new XElement(main + "text", new XElement(main + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), words.ToString()));
    }

    /// <summary>Changes the comments of a thread, and the note that repeats them.</summary>
    static void Change(Worksheet sheet, string id, Action<XDocument, List<XElement>> change)
    {
        Refusals.Unshared(sheet.Workbook);
        var package = sheet.Workbook.Package;
        if (sheet.Index < 0 || Part(sheet) is not { } part || package.ReadXml(part) is not { } document || Thread(document, id) is not { Count: > 0 } thread)
            throw new InvalidOperationException("The thread is no longer in the workbook.");
        change(document, thread);
        package.Replace(part, PackageParts.Bytes(document));
        var cell = (string?)thread[0].Attribute("ref");
        if (package.Relationships(sheet.Part!).FirstOrDefault(r => r.Is("comments") && !r.External && package.Exists(r.Target)) is not { } notes)
            return;
        var comments = package.ReadXml(notes.Target);
        if (comments.Root!.Descendants().FirstOrDefault(e => e.Name.LocalName == "comment" && (string?)e.Attribute("ref") == cell) is not { } note)
            return;
        note.Elements().Where(e => e.Name.LocalName == "text").Remove();
        note.AddFirst(Words(note.Name.Namespace, Thread(document, id)));
        package.Replace(notes.Target, PackageParts.Bytes(comments));
    }

    public static void Resolve(Worksheet sheet, string id, bool done) => Change(sheet, id, (_, thread) => thread[0].SetAttributeValue("done", done ? "1" : null));

    public static void Reply(Worksheet sheet, string id, string text, string author) => Change(sheet, id, (document, thread) =>
        thread[^1].AddAfterSelf(Made(sheet.Workbook, (string)thread[0].Attribute("ref")!, text, author, NewId(), (string)thread[0].Attribute("id")!)));

    /// <summary>Gives one comment of a thread another text, or takes it away.</summary>
    public static void Edit(Worksheet sheet, string id, int index, string? text) => Change(sheet, id, (_, thread) =>
    {
        ArgumentOutOfRangeException.ThrowIfNegative(index);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(index, thread.Count);
        if (text == null)
        {
            thread[index].Remove();
            return;
        }
        // Who is mentioned stands by its place in the text, which is another now.
        thread[index].Elements(Threads + "mentions").Remove();
        thread[index].SetElementValue(Threads + "text", XString.Encode(Openable.Text(text)));
    });

    public static void Delete(Worksheet sheet, string id)
    {
        Refusals.Unshared(sheet.Workbook);
        var package = sheet.Workbook.Package;
        if (sheet.Index < 0 || Part(sheet) is not { } part || package.ReadXml(part) is not { } document || Thread(document, id) is not { Count: > 0 } thread)
            throw new InvalidOperationException("The thread is no longer in the workbook.");
        var cell = CellRef.Parse((string)thread[0].Attribute("ref")!);
        thread.ForEach(c => c.Remove());
        if (Comments(document).Any())
            package.Replace(part, PackageParts.Bytes(document));
        else
            SheetParts.Remove(package, sheet.Part!, package.Relationships(sheet.Part!).First(r => r.Target == part));
        CommentEdits.Remove(sheet, cell);
    }
}
