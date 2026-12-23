using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx.Queries;

/// <summary>How much of a page's formats its cells take.</summary>
public enum WebFormats
{
    None,
    /// <summary>The fonts and colors, but not how the page joins cells.</summary>
    RichText,
    All,
}

/// <summary>What is taken of a connection's page, as Excel's "New Web Query" asks for it.</summary>
public sealed class WebSettings
{
    readonly WorkbookConnection connection;
    XElement element;

    internal WebSettings(WorkbookConnection connection, XElement element) => (this.connection, this.element) = (connection, element);

    bool Flag(string attribute) => (string?)element.Attribute(attribute) is "1" or "true";

    string? Said(string attribute) => (string?)element.Attribute(attribute) is { } text ? XString.Decode(text) : null;

    void Set(string attribute, string? value) => Change(e => e.SetAttributeValue(attribute, value == null ? null : XString.Encode(value)));

    void Change(Action<XElement> change) => connection.Change(one =>
    {
        element = one.Elements().First(e => e.Name.LocalName == "webPr");
        change(element);
    });

    /// <summary>
    /// The page's address. A parameter stands in it as ["name"] or ["name","What to ask the user"]; where its value comes from
    /// is said by the connection's parameters (<see cref="WorkbookConnection.Parameters"/>), which are those named here.
    /// </summary>
    public string Address
    {
        get => Said("url") ?? "";
        set
        {
            Set("url", value);
            connection.Change(WorkbookConnection.NameParameters);
        }
    }

    /// <summary>What is sent to the page for an answer (a form's fields); null for a page that is only fetched.</summary>
    public string? Post
    {
        get => Said("post");
        set
        {
            Set("post", value);
            connection.Change(WorkbookConnection.NameParameters);
        }
    }

    /// <summary>Whether only tables of the page are taken: those of <see cref="Tables"/>, or all where it names none; else its whole text.</summary>
    public bool TablesOnly
    {
        get => Flag("htmlTables");
        set => Set("htmlTables", value ? "1" : null);
    }

    /// <summary>
    /// The tables taken: each by its number in the page, counted from 1, or by its name (id). None are all. Text of fixed columns
    /// (pre) counts as a table, but has no name; a table within another counts behind it.
    /// </summary>
    public IReadOnlyList<string> Tables
    {
        get => [.. element.Elements().Where(e => e.Name.LocalName == "tables").Elements().Select(e => e.Name.LocalName switch
        {
            "x" => (string?)e.Attribute("v") ?? "",
            "s" => XString.Decode((string?)e.Attribute("v") ?? ""),
            _ => "",
        }).Where(t => t.Length > 0)];
        set => Change(e =>
        {
            var main = e.Name.Namespace;
            e.Elements().Where(t => t.Name.LocalName == "tables").Remove();
            e.SetAttributeValue("htmlTables", "1");
            if (value.Count > 0)
                e.Add(new XElement(main + "tables", new XAttribute("count", value.Count), value.Select(t => int.TryParse(t, NumberStyles.None, CultureInfo.InvariantCulture, out var number)
                    ? new XElement(main + "x", new XAttribute("v", number)) : new XElement(main + "s", new XAttribute("v", XString.Encode(t))))));
        });
    }

    /// <summary>How much of the page's formats the cells take.</summary>
    public WebFormats Formats
    {
        get => (string?)element.Attribute("htmlFormat") switch { "rtf" => WebFormats.RichText, "all" => WebFormats.All, _ => WebFormats.None };
        set => Set("htmlFormat", value switch { WebFormats.RichText => "rtf", WebFormats.All => "all", _ => null });
    }

    /// <summary>Whether text the page has with fixed columns (pre) is taken apart into cells.</summary>
    public bool SplitPreformatted
    {
        get => Flag("parsePre");
        set => Set("parsePre", value ? "1" : null);
    }

    /// <summary>Whether several separators in a row count as one there.</summary>
    public bool Joined
    {
        get => Flag("consecutive");
        set => Set("consecutive", value ? "1" : null);
    }

    /// <summary>Whether what looks like a date is left as text.</summary>
    public bool DatesAsText
    {
        get => Flag("textDates");
        set => Set("textDates", value ? "1" : null);
    }
}
