using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace XlsxCheck.Checks;

/// <summary>
/// What a saved workbook says about a sheet's filters and sorts, as lines both sides write alike: the sheet's mark
/// of a filter that hides rows, its hidden rows, its autoFilter and sortState, the names Excel keeps for filters
/// (_FilterDatabase, Criteria, Extract) and each table's range, autoFilter and sortState. Markup is written without
/// namespaces, its attributes in the order of their names, without the ids Excel gives parts for its revisions.
/// </summary>
public static class SortFilterMarkup
{
    static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    const string OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    /// <summary>The names of the filters' own: of the filtered range, of an advanced filter's criteria and of what it copied.</summary>
    static readonly string[] FilterNames = ["_xlnm._FilterDatabase", "_xlnm.Criteria", "_xlnm.Extract"];

    public static List<string> Read(byte[] file, string sheetName)
    {
        using var zip = new ZipArchive(new MemoryStream(file, false), ZipArchiveMode.Read);
        var lines = new List<string>();
        var main = Target(zip, "/", "officeDocument") ?? "/xl/workbook.xml";
        var book = Xml(zip, main)!.Root!;
        var space = book.Name.Namespace;
        var sheets = book.Element(space + "sheets")?.Elements(space + "sheet").ToList() ?? [];
        var index = sheets.FindIndex(s => string.Equals((string?)s.Attribute("name"), sheetName, StringComparison.OrdinalIgnoreCase));
        if (index < 0)
            return ["no sheet " + sheetName];
        foreach (var name in book.Element(space + "definedNames")?.Elements(space + "definedName") ?? [])
        {
            var named = (string?)name.Attribute("name") ?? "";
            if (FilterNames.Contains(named, StringComparer.OrdinalIgnoreCase) && (string?)name.Attribute("localSheetId") == index.ToString(System.Globalization.CultureInfo.InvariantCulture))
                lines.Add($"name {named} {name.Value}{((string?)name.Attribute("hidden") is "1" or "true" ? " hidden" : "")}");
        }
        var id = (string?)sheets[index].Attribute(XName.Get("id", OfficeRelationships));
        var part = id == null ? null : Target(zip, main, null, id);
        if (part == null || Xml(zip, part)?.Root is not { } sheet)
            return lines;
        // The formats the sort conditions and filters name by number, written out: the numbers are the stylesheet's.
        var styles = Relations(zip, main).FirstOrDefault(r => r.Type.EndsWith("/styles", StringComparison.Ordinal)).Target;
        var dxfs = (styles == null ? null : Xml(zip, styles)?.Root?.Elements().FirstOrDefault(e => e.Name.LocalName == "dxfs")?.Elements().ToList()) ?? [];
        var ns = sheet.Name.Namespace;
        if ((string?)sheet.Element(ns + "sheetPr")?.Attribute("filterMode") is "1" or "true")
            lines.Add("filterMode");
        var hidden = new List<int>();
        foreach (var row in sheet.Element(ns + "sheetData")?.Elements(ns + "row") ?? [])
        {
            if ((string?)row.Attribute("hidden") is "1" or "true" && int.TryParse((string?)row.Attribute("r"), out var r))
                hidden.Add(r);
        }
        if (hidden.Count > 0)
            lines.Add("hidden " + Runs(hidden));
        foreach (var merge in sheet.Element(ns + "mergeCells")?.Elements(ns + "mergeCell") ?? [])
            lines.Add("merge " + (string?)merge.Attribute("ref"));
        foreach (var format in sheet.Elements(ns + "conditionalFormatting"))
        {
            foreach (var rule in format.Elements(ns + "cfRule"))
                lines.Add($"cf {(string?)format.Attribute("sqref")} {(string?)rule.Attribute("type")} {(string?)rule.Attribute("operator")} {string.Join(" ", rule.Elements(ns + "formula").Select(f => f.Value))}".TrimEnd());
        }
        foreach (var validation in sheet.Element(ns + "dataValidations")?.Elements(ns + "dataValidation") ?? [])
            lines.Add($"dv {(string?)validation.Attribute("sqref")} {(string?)validation.Attribute("type")} {validation.Element(ns + "formula1")?.Value} {validation.Element(ns + "formula2")?.Value}".TrimEnd());
        foreach (var element in sheet.Elements().Where(e => e.Name.LocalName is "autoFilter" or "sortState"))
            lines.Add(Canonical(element, dxfs));
        foreach (var relationship in Relations(zip, part).Where(r => r.Type.EndsWith("/table", StringComparison.Ordinal)))
        {
            if (Xml(zip, relationship.Target)?.Root is not { } table)
                continue;
            var name = (string?)table.Attribute("displayName") ?? (string?)table.Attribute("name");
            lines.Add($"table {name} {(string?)table.Attribute("ref")}");
            foreach (var element in table.Elements().Where(e => e.Name.LocalName is "autoFilter" or "sortState"))
                lines.Add($"table {name} {Canonical(element, dxfs)}");
        }
        return lines;
    }

    /// <summary>The parts of a sheet's tables, each in one line, without the ids Excel gives parts for its revisions.</summary>
    public static List<string> Tables(byte[] file, string sheetName)
    {
        using var zip = new ZipArchive(new MemoryStream(file, false), ZipArchiveMode.Read);
        var main = Target(zip, "/", "officeDocument") ?? "/xl/workbook.xml";
        var book = Xml(zip, main)!.Root!;
        var space = book.Name.Namespace;
        var entry = book.Element(space + "sheets")?.Elements(space + "sheet").FirstOrDefault(s => string.Equals((string?)s.Attribute("name"), sheetName, StringComparison.OrdinalIgnoreCase));
        var id = (string?)entry?.Attribute(XName.Get("id", OfficeRelationships));
        var part = id == null ? null : Target(zip, main, null, id);
        if (part == null)
            return [];
        return Relations(zip, part).Where(r => r.Type.EndsWith("/table", StringComparison.Ordinal))
            .Select(r => Xml(zip, r.Target)?.Root).Where(t => t != null)
            .OrderBy(t => (string?)t!.Attribute("displayName"), StringComparer.Ordinal).Select(t => Canonical(t!)).ToList();
    }

    /// <summary>The notes of a sheet's cells by the cells' names, and its hyperlinks as address#place.</summary>
    public static (Dictionary<string, string> Notes, Dictionary<string, string> Links) Cells(byte[] file, string sheetName)
    {
        var (notes, links) = (new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase), new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase));
        using var zip = new ZipArchive(new MemoryStream(file, false), ZipArchiveMode.Read);
        var main = Target(zip, "/", "officeDocument") ?? "/xl/workbook.xml";
        var book = Xml(zip, main)!.Root!;
        var space = book.Name.Namespace;
        var entry = book.Element(space + "sheets")?.Elements(space + "sheet").FirstOrDefault(s => string.Equals((string?)s.Attribute("name"), sheetName, StringComparison.OrdinalIgnoreCase));
        var id = (string?)entry?.Attribute(XName.Get("id", OfficeRelationships));
        var part = id == null ? null : Target(zip, main, null, id);
        if (part == null || Xml(zip, part)?.Root is not { } sheet)
            return (notes, links);
        var relations = Relations(zip, part);
        var external = new Dictionary<string, string>();
        using (var rels = zip.GetEntry(RelationshipsOf(part).TrimStart('/'))?.Open())
        {
            if (rels != null)
            {
                foreach (var relationship in XDocument.Load(rels).Root!.Elements(Relationships + "Relationship"))
                    external[(string?)relationship.Attribute("Id") ?? ""] = (string?)relationship.Attribute("Target") ?? "";
            }
        }
        var ns = sheet.Name.Namespace;
        foreach (var link in sheet.Element(ns + "hyperlinks")?.Elements(ns + "hyperlink") ?? [])
        {
            var address = (string?)link.Attribute(XName.Get("id", OfficeRelationships)) is { } rid && external.TryGetValue(rid, out var target) ? target : "";
            foreach (var cell in ((string?)link.Attribute("ref") ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries))
                links[cell] = address + "#" + (string?)link.Attribute("location");
        }
        foreach (var relationship in relations.Where(r => r.Type.EndsWith("/comments", StringComparison.Ordinal)))
        {
            if (Xml(zip, relationship.Target)?.Root is not { } comments)
                continue;
            foreach (var comment in comments.Descendants().Where(e => e.Name.LocalName == "comment"))
                notes[(string?)comment.Attribute("ref") ?? ""] = string.Concat(comment.Descendants().Where(e => e.Name.LocalName == "t").Select(t => t.Value));
        }
        return (notes, links);
    }

    static string RelationshipsOf(string part) => part[..(part.LastIndexOf('/') + 1)] + "_rels/" + part[(part.LastIndexOf('/') + 1)..] + ".rels";

    /// <summary>Row numbers as runs: 3,5-7,9.</summary>
    static string Runs(List<int> rows)
    {
        rows.Sort();
        var text = new StringBuilder();
        for (var i = 0; i < rows.Count;)
        {
            var j = i;
            while (j + 1 < rows.Count && rows[j + 1] == rows[j] + 1)
                j++;
            if (text.Length > 0)
                text.Append(',');
            text.Append(rows[i]);
            if (j > i)
                text.Append('-').Append(rows[j]);
            i = j + 1;
        }
        return text.ToString();
    }

    /// <summary>
    /// An element as the lines write it: local names, attributes by name, without namespaces and revision ids; a
    /// differential format named by its number (dxfId) written out in brackets.
    /// </summary>
    public static string Canonical(XElement element, IReadOnlyList<XElement>? dxfs = null)
    {
        var text = new StringBuilder();
        Write(element, text, dxfs ?? []);
        return text.ToString();

        static void Write(XElement element, StringBuilder text, IReadOnlyList<XElement> dxfs)
        {
            text.Append('<').Append(element.Name.LocalName);
            foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.LocalName is not ("uid" or "Ignorable")).OrderBy(a => a.Name.LocalName, StringComparer.Ordinal))
            {
                text.Append(' ').Append(attribute.Name.LocalName).Append("=\"");
                if (attribute.Name.LocalName == "dxfId" && int.TryParse(attribute.Value, out var number) && number >= 0 && number < dxfs.Count)
                {
                    text.Append('[');
                    Write(dxfs[number], text, []);
                    text.Append(']');
                }
                else
                    text.Append(attribute.Value);
                text.Append('"');
            }
            // Of the extensions those that ask a field of the cells' entities: a filter's, a sort's.
            var children = element.Elements().Where(e => e.Name.LocalName != "extLst" || element.Name.LocalName == "filterColumn"
                || element.Name.LocalName == "sortState" && e.Descendants().Any(d => d.Name.LocalName == "richSortCondition")).ToList();
            if (children.Count == 0 && element.Value.Length == 0)
            {
                text.Append("/>");
                return;
            }
            text.Append('>');
            if (children.Count == 0)
                text.Append(element.Value);
            foreach (var child in children)
                Write(child, text, dxfs);
            text.Append("</").Append(element.Name.LocalName).Append('>');
        }
    }

    static XDocument? Xml(ZipArchive zip, string part)
    {
        var entry = zip.GetEntry(part.TrimStart('/'));
        if (entry == null)
            return null;
        using var stream = entry.Open();
        return XDocument.Load(stream);
    }

    static List<(string Id, string Type, string Target)> Relations(ZipArchive zip, string source)
    {
        var folder = source == "/" ? "" : source[..(source.LastIndexOf('/') + 1)];
        var rels = source == "/" ? "/_rels/.rels" : folder + "_rels/" + source[(source.LastIndexOf('/') + 1)..] + ".rels";
        var list = new List<(string, string, string)>();
        foreach (var relationship in Xml(zip, rels)?.Root?.Elements(Relationships + "Relationship") ?? [])
        {
            var target = (string?)relationship.Attribute("Target") ?? "";
            if ((string?)relationship.Attribute("TargetMode") == "External")
                continue;
            list.Add(((string?)relationship.Attribute("Id") ?? "", (string?)relationship.Attribute("Type") ?? "", Resolve(folder, target)));
        }
        return list;
    }

    static string? Target(ZipArchive zip, string source, string? type, string? id = null) =>
        Relations(zip, source).FirstOrDefault(r => id != null ? r.Id == id : r.Type.EndsWith("/" + type, StringComparison.Ordinal)).Target;

    /// <summary>A relationship's target as a part's name from the root.</summary>
    static string Resolve(string folder, string target)
    {
        if (target.StartsWith('/'))
            return target;
        var parts = (folder.TrimStart('/') + target).Split('/').ToList();
        for (var i = 0; i < parts.Count; i++)
        {
            if (parts[i] == "..")
            {
                parts.RemoveAt(i);
                if (i > 0)
                    parts.RemoveAt(--i);
                i--;
            }
            else if (parts[i] == ".")
                parts.RemoveAt(i--);
        }
        return "/" + string.Join('/', parts);
    }
}
