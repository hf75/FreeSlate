using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Workbook.DocumentInspectors: what looks for things in the workbook that are not seen, and takes them out (<see cref="Workbook.CountUnseen"/>).</summary>
sealed class DocumentInspectorsObject(Workbook book) : BookPart(book)
{
    static readonly UnseenContent[] kinds = Enum.GetValues<UnseenContent>();

    public static readonly VbaType Described = VbaType.Of<DocumentInspectorsObject>("DocumentInspectors", t =>
    {
        t.Collection("DocumentInspector", _ => kinds.Length, (o, index) => index.ToInt32() is >= 1 and var place && place <= kinds.Length ? new DocumentInspectorObject(o.Book, kinds[place - 1]) : throw ExcelErrors.OutOfRange());
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

sealed class DocumentInspectorObject(Workbook book, UnseenContent kind) : BookPart(book)
{
    /// <summary>What Excel calls them, with the letter that chooses them, and what they do in words of our own.</summary>
    static readonly Dictionary<UnseenContent, (string Name, string German, string About, string GermanAbout)> words = new()
    {
        [UnseenContent.CustomXml] = ("Custom &XML Data", "Benutzerdefinierte &XML-Daten", "Looks for data in XML that is kept in the workbook.", "Sucht nach XML-Daten, die in der Arbeitsmappe liegen."),
        [UnseenContent.HeadersAndFooters] = ("&Headers and Footers", "&Kopf- und Fußzeilen", "Looks for headers and footers of printed pages.", "Sucht nach Kopf- und Fußzeilen gedruckter Seiten."),
        [UnseenContent.HiddenLines] = ("Hidden Rows &and Columns", "Ausgeblendete Zeilen &und Spalten", "Looks for hidden rows and columns that hold something.", "Sucht nach ausgeblendeten Zeilen und Spalten, in denen etwas steht."),
        [UnseenContent.HiddenSheets] = ("Hidden &Worksheets", "Ausgeblendete &Arbeitsblätter", "Looks for hidden sheets.", "Sucht nach ausgeblendeten Blättern."),
        [UnseenContent.HiddenObjects] = ("&Invisible Content", "Nicht &sichtbarer Inhalt", "Looks for objects that are hidden, not for those behind others.", "Sucht nach ausgeblendeten Objekten, nicht nach solchen hinter anderen."),
    };

    public override VbaObject? Parent => new DocumentInspectorsObject(Book);

    public static readonly VbaType Described = VbaType.Of<DocumentInspectorObject>("DocumentInspector", t =>
    {
        t.Get("Name As String", o => o.InGerman ? words[o.Kind].German : words[o.Kind].Name);
        t.Get("Description As String", o => o.InGerman ? words[o.Kind].GermanAbout : words[o.Kind].About);
        t.Method("Inspect(ByRef Status As MsoDocInspectorStatus, ByRef Results As String)", (o, a) => o.Say(a, Inspection.Count(o.Book, o.Kind)));
        t.Method("Fix(ByRef Status As MsoDocInspectorStatus, ByRef Results As String)", async (o, a) =>
        {
            try
            {
                o.Book.RemoveUnseen(o.Kind);
            }
            catch (InvalidOperationException e)
            {
                // msoDocInspectorStatusError
                a.Set(0, 2);
                a.Set(1, e.Message);
                return;
            }
            await o.Excel.Affected(o.Book);
            a.Set(0, 0);
            a.Set(1, o.InGerman ? "Alles Gefundene wurde entfernt." : "All that was found has been removed.");
        });
        t.Default("Name");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    UnseenContent Kind => kind;

    bool InGerman => Excel.Culture.Language.Name == "de";

    /// <summary>Whether something was found (1, msoDocInspectorStatusIssueFound), and how much.</summary>
    void Say(VbaArguments a, int[] found)
    {
        a.Set(0, found.Sum() > 0 ? 1 : 0);
        string[] parts = Kind switch
        {
            UnseenContent.CustomXml => InGerman ? ["XML-Daten"] : ["XML data"],
            UnseenContent.HeadersAndFooters => InGerman ? ["Kopfzeilen", "Fußzeilen"] : ["headers", "footers"],
            UnseenContent.HiddenLines => InGerman ? ["ausgeblendete Zeilen", "ausgeblendete Spalten"] : ["hidden rows", "hidden columns"],
            UnseenContent.HiddenSheets => InGerman ? ["ausgeblendete Blätter"] : ["hidden sheets"],
            _ => InGerman ? ["ausgeblendete Objekte"] : ["hidden objects"],
        };
        a.Set(1, found.Sum() == 0 ? InGerman ? "Es wurde nichts gefunden." : "Nothing was found."
            : (InGerman ? "Gefunden: " : "Found: ") + string.Join(", ", parts.Zip(found).Where(p => p.Second > 0).Select(p => $"{p.First} ({p.Second})")));
    }
}

/// <summary>Workbook.Permission: who may do what with the workbook. That is kept by a service for rights, which the engine does not ask: there are none.</summary>
sealed class PermissionObject(Workbook book) : BookPart(book)
{
    const string Service = "needs a service that keeps the rights";

    public static readonly VbaType Described = VbaType.Of<PermissionObject>("Permission", t =>
    {
        t.Get("Count As Long", _ => 0);
        t.Get("Item(Index) As UserPermission", (_, _) => throw ExcelErrors.OutOfRange());
        t.Each(_ => []);
        t.Property("Enabled As Boolean", _ => false, (_, value) =>
        {
            if (value.ToBoolean())
                throw ExcelErrors.NotDone("Permission.Enabled " + Service);
        });
        t.Kept("EnableTrustedBrowser As Boolean", false);
        t.Kept("StoreLicenses As Boolean", false);
        foreach (var text in new[] { "DocumentAuthor", "RequestPermissionURL", "DoubleKeyEncryptionUrl", "SensitivityLabelId" })
            t.Kept(text + " As String", "");
        t.Get("PolicyName As String", _ => "");
        t.Get("PolicyDescription As String", _ => "");
        t.Get("PermissionFromPolicy As Boolean", _ => false);
        t.Method("RemoveAll", _ => { });
        t.Harmless("Count, Item, EnableTrustedBrowser, StoreLicenses, DocumentAuthor, RequestPermissionURL, DoubleKeyEncryptionUrl, SensitivityLabelId, PolicyName, PolicyDescription, PermissionFromPolicy, RemoveAll");
        t.Refused("Add, ApplyPolicy", Service);
        t.Default("Item");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}

/// <summary>Workbook.Research: words looked up at services of the web, which the engine does not ask.</summary>
sealed class ResearchObject(Workbook book) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<ResearchObject>("Research", t =>
    {
        t.Refused("Query, IsResearchService, SetLanguagePair", "asks services of the web");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;
}
