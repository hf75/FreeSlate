using System.Xml.Linq;
using FreeSlate.Docx.Citations;

namespace FreeSlate.Odf;

/// <summary>
/// The sources of Word's bibliography (see Docx.Citations) and the marks of OpenDocument's, which each carry the data of their source:
/// kinds, people and fields under the names they have here and there. What Word has no name for it keeps under ours.
/// </summary>
static class OdfSources
{
    /// <summary>The setting a file of ours keeps the whole list in, with what the marks have no place for and the sources nobody cites.</summary>
    public const string Setting = "WordSources";

    /// <summary>The kinds of OpenDocument and of Word; the first that fits counts each way.</summary>
    static readonly (string Mark, string Source)[] Kinds =
    [
        ("book", "Book"), ("booklet", "Book"), ("inbook", "BookSection"), ("incollection", "BookSection"), ("article", "JournalArticle"), ("journal", "ArticleInAPeriodical"),
        ("inproceedings", "ConferenceProceedings"), ("conference", "ConferenceProceedings"), ("proceedings", "ConferenceProceedings"), ("techreport", "Report"), ("manual", "Report"),
        ("mastersthesis", "Report"), ("phdthesis", "Report"), ("www", "InternetSite"), ("www", "DocumentFromInternetSite"), ("misc", "ElectronicSource"),
    ];

    /// <summary>The field that keeps a kind of OpenDocument's which Word's kind does not lead back to.</summary>
    const string Type = "BibliographyType";

    static readonly string[] Names =
    [
        "title", "booktitle", "journal", "year", "month", "address", "publisher", "edition", "volume", "number", "pages", "chapter", "isbn", "issn", "url", "institution", "school", "organizations",
        "howpublished", "report-type", "series", "note", "annote", "custom1", "custom2", "custom3", "custom4", "custom5",
    ];

    static string KindOf(string mark) => Kinds.FirstOrDefault(k => k.Mark == mark).Source ?? "Misc";

    static string MarkOf(string kind) => Kinds.FirstOrDefault(k => k.Source == kind).Mark ?? "misc";

    /// <summary>What Word calls a part of a mark in a source of a kind.</summary>
    static string FieldOf(string name, string type, string kind) => name switch
    {
        "booktitle" => kind switch { "ConferenceProceedings" => "ConferenceName", "InternetSite" or "DocumentFromInternetSite" => "InternetSiteTitle", _ => "BookTitle" },
        "journal" => kind == "ArticleInAPeriodical" ? "PeriodicalTitle" : "JournalName",
        "address" => "City",
        "number" => "Issue",
        "chapter" => "ChapterNumber",
        "isbn" => kind is "JournalArticle" or "ArticleInAPeriodical" ? "ISBN" : "StandardNumber",
        "issn" => kind is "JournalArticle" or "ArticleInAPeriodical" ? "StandardNumber" : "ISSN",
        "url" => "URL",
        "institution" => type is "mastersthesis" or "phdthesis" ? "Organization" : "Institution",
        "school" => type is "mastersthesis" or "phdthesis" ? "Institution" : "School",
        "howpublished" => "Medium",
        "report-type" => "ThesisType",
        "note" => "Comments",
        _ => char.ToUpperInvariant(name[0]) + name[1..],
    };

    /// <summary>The source a mark tells of.</summary>
    /// <param name="titled">Whether its title is one, not what a citation of Word's shows.</param>
    public static Source Read(XElement mark, string tag, bool titled)
    {
        string? Said(string name) => (string?)mark.Attribute(OdfNs.Text + name) is { } value && value.Trim() is { Length: > 0 } text ? text : null;
        var type = Said("bibliography-type") ?? "misc";
        var kind = KindOf(type);
        var roles = new Dictionary<string, Contributors>(StringComparer.Ordinal);
        if (Said("author") is { } author)
            roles["Author"] = People(author);
        if (Said("editor") is { } editor)
            roles["Editor"] = People(editor);
        var fields = new List<KeyValuePair<string, string>>();
        foreach (var name in Names)
        {
            if ((name != "title" || titled) && Said(name) is { } value)
                fields.Add(new(FieldOf(name, type, kind), value));
        }
        if (MarkOf(kind) != type)
            fields.Add(new(Type, type));
        return new Source(tag, kind, roles, fields);
    }

    /// <summary>What a mark says of its source.</summary>
    public static IEnumerable<XAttribute> Write(Source source, bool titled)
    {
        var type = source[Type] is { } kept && (KindOf(kept) == source.Type || source.Type == "Misc") && kept.All(c => char.IsAsciiLetterOrDigit(c)) ? kept : MarkOf(source.Type);
        yield return new XAttribute(OdfNs.Text + "bibliography-type", type);
        if (source.Role("Author") is { } authors)
            yield return new XAttribute(OdfNs.Text + "author", Said(authors));
        if (source.Role("Editor") is { } editors)
            yield return new XAttribute(OdfNs.Text + "editor", Said(editors));
        foreach (var name in Names)
        {
            if ((name != "title" || titled) && source[FieldOf(name, type, source.Type)] is { } value)
                yield return new XAttribute(OdfNs.Text + name, value);
        }
    }

    /// <summary>The people a text names, "Last, First; Last, First"; any other text is a name that stays as it is.</summary>
    static Contributors People(string text)
    {
        var people = new List<Person>();
        foreach (var one in text.Split(';', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
        {
            if (one.Split(',', StringSplitOptions.TrimEntries) is not [{ Length: > 0 } last, { Length: > 0 } given])
                return new Contributors([], text);
            var names = given.Split(' ', 2, StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
            people.Add(new Person(last, names[0], names.Length > 1 ? names[1] : null));
        }
        return people.Count > 0 ? new Contributors(people) : new Contributors([], text);
    }

    static string Said(Contributors names) => names.People.Count == 0 ? names.Corporate ?? "" : string.Join("; ", names.People.Select(p =>
        string.Join(' ', new[] { p.First, p.Middle }.Where(n => !string.IsNullOrEmpty(n))) is { Length: > 0 } given ? p.Last + ", " + given : p.Last));
}
