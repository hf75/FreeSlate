using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

// What a table keeps beside its cells: remarks for people, and the title a program gave it where formulas could not name it so.
public sealed partial class Table
{
    static readonly XNamespace Later = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";

    const string LaterTable = "{504A1905-F514-4f6f-8877-14C23A59335A}";

    /// <summary>The remark Excel's Name Manager shows beside the table's name; null for none.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public string? Comment
    {
        get => (string?)Root.Attribute("comment") is { Length: > 0 } text ? XString.Decode(text) : null;
        set => TableEditor.Change(Unprotected, root => root.SetAttributeValue("comment", string.IsNullOrEmpty(value) ? null : RangeTables.Markup(value)), true);
    }

    /// <summary>What stands for the table where it cannot be seen: its title; null for none.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public string? AlternativeText
    {
        get => Alternative("altText");
        set => SetAlternative("altText", value);
    }

    /// <summary>What stands for the table where it cannot be seen: what it says; null for none.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public string? AlternativeSummary
    {
        get => Alternative("altTextSummary");
        set => SetAlternative("altTextSummary", value);
    }

    /// <summary>The table's title: its name, or a text that is none, which programs may give it (measured: ListObject.Name takes "has blank", and formulas go on naming the table as before).</summary>
    internal string Title
    {
        get => (string?)Root.Attribute("name") is { Length: > 0 } text ? XString.Decode(text) : Name;
        set => TableEditor.Change(Unprotected, root => root.SetAttributeValue("name", RangeTables.Markup(value)), true);
    }

    XElement Root => Sheet.Workbook.Package.ReadXml(Current.Part).Root!;

    string? Alternative(string name) => (string?)Root.Element(Root.Name.Namespace + "extLst")?.Descendants(Later + "table").FirstOrDefault()?.Attribute(name) is { Length: > 0 } text ? XString.Decode(text) : null;

    void SetAlternative(string name, string? value) => TableEditor.Change(Unprotected, root =>
    {
        var main = root.Name.Namespace;
        var list = root.Element(main + "extLst");
        var element = list?.Descendants(Later + "table").FirstOrDefault();
        if (element == null)
        {
            if (string.IsNullOrEmpty(value))
                return;
            if (list == null)
                root.Add(list = new XElement(main + "extLst"));
            element = new XElement(Later + "table");
            list.Add(new XElement(main + "ext", new XAttribute("uri", LaterTable), new XAttribute(XNamespace.Xmlns + "x14", Later.NamespaceName), element));
        }
        element.SetAttributeValue(name, string.IsNullOrEmpty(value) ? null : RangeTables.Markup(value));
        if (!element.HasAttributes)
        {
            element.Parent!.Remove();
            if (!list!.HasElements)
                list.Remove();
        }
    }, true);
}
