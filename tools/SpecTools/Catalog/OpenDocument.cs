using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace SpecTools.Catalog;

/// <summary>
/// The format catalog of OpenDocument: the elements of its RELAX NG schema with their attributes, children and parents,
/// and where the specification (ODF 1.3, part 3) describes them, one file per namespace in catalog/format/opendocument.
/// </summary>
public static partial class OpenDocument
{
    static readonly XNamespace Rng = "http://relaxng.org/ns/structure/1.0";

    /// <summary>What an element pattern holds: found by following the definitions, not into other elements.</summary>
    sealed class Content
    {
        public Dictionary<string, AttributeEntry> Attributes { get; } = new(StringComparer.Ordinal);
        public HashSet<string> Children { get; } = new(StringComparer.Ordinal);
        public bool Text { get; set; }
    }

    static string Folder => Path.Combine(Repo.Catalog, "format", "opendocument");

    public static void Run()
    {
        if (!File.Exists(Sources.OpenDocumentSchema))
            throw new InvalidOperationException("The schema of OpenDocument is missing; run `fetch` first.");
        var grammar = XDocument.Load(Sources.OpenDocumentSchema).Root!;
        var defines = grammar.Elements(Rng + "define").ToLookup(d => (string)d.Attribute("name")!);
        var contents = new Dictionary<string, Content>(StringComparer.Ordinal);
        foreach (var element in grammar.Descendants(Rng + "element"))
        {
            foreach (var name in Names(element))
            {
                if (!contents.TryGetValue(name, out var content))
                    contents[name] = content = new Content();
                Read(element.Elements().Where(e => e.Name != Rng + "name" && !IsNameChoice(e)), content, required: true, defines, []);
            }
        }

        var sections = Sections();
        var parents = contents.SelectMany(p => p.Value.Children.Select(c => (Child: c, Parent: p.Key))).ToLookup(p => p.Child, p => p.Parent);
        var roots = grammar.Element(Rng + "start")!.Descendants(Rng + "ref").SelectMany(r => defines[(string)r.Attribute("name")!]).SelectMany(d => d.Elements(Rng + "element")).SelectMany(Names).ToHashSet();
        Directory.CreateDirectory(Folder);
        foreach (var stale in Directory.GetFiles(Folder))
            File.Delete(stale);
        var namespaces = new List<NamespaceEntry>();
        foreach (var group in contents.GroupBy(p => p.Key[..p.Key.IndexOf(':')]).OrderBy(g => g.Key, StringComparer.Ordinal))
        {
            var entry = new NamespaceEntry
            {
                Prefix = group.Key,
                Uri = grammar.GetNamespaceOfPrefix(group.Key)!.NamespaceName,
                Area = "OpenDocument",
                InScope = true,
                Source = "OpenDocument 1.3, OpenDocument-v1.3-schema.rng",
                Elements = [.. group.OrderBy(p => p.Key, StringComparer.Ordinal).Select(p => new ElementEntry
                {
                    Name = p.Key,
                    Global = roots.Contains(p.Key) ? true : null,
                    Text = p.Value.Text ? "text" : null,
                    Attributes = [.. p.Value.Attributes.Values.OrderBy(a => a.Name, StringComparer.Ordinal)],
                    Children = [.. p.Value.Children.Order(StringComparer.Ordinal)],
                    Parents = [.. parents[p.Key].Distinct().Order(StringComparer.Ordinal)],
                    Spec = sections.TryGetValue(p.Key, out var found) ? found : [],
                })],
            };
            entry.Counts = new NamespaceCounts(entry.Elements.Count, entry.Elements.Sum(e => e.Attributes.Count), 0, 0, 0, entry.Elements.Sum(e => e.Attributes.Sum(a => a.Values?.Count ?? 0)),
                entry.Elements.SelectMany(e => e.Spec).Select(s => s.Section).Distinct().Count(), 0);
            namespaces.Add(entry);
            Json.Write(Path.Combine(Folder, group.Key + ".json"), entry);
            File.WriteAllText(Path.Combine(Folder, group.Key + ".md"), Page(entry));
        }
        File.WriteAllText(Path.Combine(Folder, "README.md"), Overview(namespaces));
        Console.WriteLine($"OpenDocument: {namespaces.Count} namespaces, {namespaces.Sum(n => n.Counts!.Elements)} elements, {namespaces.Sum(n => n.Counts!.Attributes)} attributes");
    }

    /// <summary>The names an element or attribute pattern stands for; none for "any name".</summary>
    static IEnumerable<string> Names(XElement pattern) => (string?)pattern.Attribute("name") is { } name ? [name]
        : pattern.Elements(Rng + "name").Concat(pattern.Elements(Rng + "choice").Where(IsNameChoice).Take(1).Elements(Rng + "name")).Select(n => n.Value.Trim());

    static bool IsNameChoice(XElement e) => e.Name == Rng + "choice" && e.Elements().Any() && e.Elements().All(c => c.Name == Rng + "name");

    static void Read(IEnumerable<XElement> patterns, Content into, bool required, ILookup<string, XElement> defines, HashSet<string> open)
    {
        foreach (var pattern in patterns)
        {
            switch (pattern.Name.LocalName)
            {
                case "ref":
                    var name = (string)pattern.Attribute("name")!;
                    if (open.Add(name))
                    {
                        Read(defines[name].Elements(), into, required, defines, open);
                        open.Remove(name);
                    }
                    break;
                case "element":
                    into.Children.UnionWith(Names(pattern));
                    break;
                case "attribute":
                    foreach (var attribute in Names(pattern))
                    {
                        var values = new List<string>();
                        var types = new List<string>();
                        Value(pattern.Elements().Where(e => e.Name != Rng + "name" && !IsNameChoice(e)), values, types, defines, []);
                        // The same attribute may be said in several places, each with values of its own.
                        if (into.Attributes.TryGetValue(attribute, out var before))
                        {
                            values = [.. (before.Values ?? []).Union(values)];
                            types = [.. before.Type.Split(" or ", StringSplitOptions.RemoveEmptyEntries).Union(types)];
                        }
                        into.Attributes[attribute] = new AttributeEntry(attribute, string.Join(" or ", types.Distinct()), (required || before?.Required == true) ? true : null, null, values.Count > 0 ? [.. values.Distinct()] : null);
                    }
                    break;
                case "text" or "data" or "value":
                    into.Text = true;
                    break;
                case "mixed":
                    into.Text = true;
                    Read(pattern.Elements(), into, required, defines, open);
                    break;
                default:
                    Read(pattern.Elements(), into, required && pattern.Name.LocalName is "group" or "interleave" or "oneOrMore", defines, open);
                    break;
            }
        }
    }

    /// <summary>What an attribute may say: its words, and the types of what is no word of the schema.</summary>
    static void Value(IEnumerable<XElement> patterns, List<string> values, List<string> types, ILookup<string, XElement> defines, HashSet<string> open)
    {
        foreach (var pattern in patterns)
        {
            switch (pattern.Name.LocalName)
            {
                case "value":
                    values.Add(pattern.Value);
                    break;
                case "text":
                    types.Add("string");
                    break;
                case "data":
                    types.Add((string)pattern.Attribute("type")!);
                    break;
                case "ref":
                    var name = (string)pattern.Attribute("name")!;
                    if (!open.Add(name))
                        break;
                    // Types of a pattern or a number go by their name; those that only list words by the words.
                    if (defines[name].Descendants(Rng + "data").Any() || defines[name].Descendants(Rng + "text").Any())
                        types.Add(name);
                    else
                        Value(defines[name].Elements(), values, types, defines, open);
                    break;
                default:
                    Value(pattern.Elements(), values, types, defines, open);
                    break;
            }
        }
    }

    /// <summary>Where the specification describes each element: the sections that have its name for a title.</summary>
    static Dictionary<string, List<SpecRef>> Sections()
    {
        var found = new Dictionary<string, List<SpecRef>>(StringComparer.Ordinal);
        if (!File.Exists(Sources.OpenDocumentText))
            return found;
        foreach (Match heading in Heading().Matches(File.ReadAllText(Sources.OpenDocumentText)))
        {
            var text = Spaces().Replace(WebUtility.HtmlDecode(Tag().Replace(heading.Groups[1].Value, "")), " ").Trim();
            // The parts on attributes and properties (19, 20) name elements only to tell apart what they hold.
            if (ElementTitle().Match(text) is { Success: true } title && !title.Groups[1].Value.StartsWith("19.", StringComparison.Ordinal) && !title.Groups[1].Value.StartsWith("20.", StringComparison.Ordinal))
            {
                if (!found.TryGetValue(title.Groups[2].Value, out var list))
                    found[title.Groups[2].Value] = list = [];
                list.Add(new SpecRef("ODF-1.3-3", title.Groups[1].Value, $"<{title.Groups[2].Value}>", 0));
            }
        }
        return found;
    }

    static string Page(NamespaceEntry ns)
    {
        var md = new StringBuilder();
        md.AppendLine($"# {ns.Prefix}: OpenDocument");
        md.AppendLine();
        md.AppendLine($"`{ns.Uri}`");
        md.AppendLine();
        md.AppendLine($"{ns.Counts!.Elements:N0} elements with {ns.Counts.Attributes:N0} attributes. Full detail (types and values of the attributes): [{ns.Prefix}.json]({ns.Prefix}.json)");
        md.AppendLine();
        foreach (var e in ns.Elements)
        {
            md.AppendLine($"### {e.Name}");
            md.AppendLine();
            if (e.Spec.Count > 0)
                md.AppendLine($"- Specification: {string.Join(", ", e.Spec.Select(s => "§" + s.Section))}");
            if (e.Attributes.Count > 0)
                md.AppendLine($"- Attributes: {string.Join(", ", e.Attributes.Select(a => $"`{a.Name}`{(a.Required == true ? "!" : "")}"))}");
            if (e.Children.Count > 0)
                md.AppendLine($"- Children: {string.Join(", ", e.Children.Select(c => $"`{c}`"))}");
            if (e.Parents.Count > 0)
                md.AppendLine($"- Parents: {string.Join(", ", e.Parents.Select(p => $"`{p}`"))}");
            if (e.Text != null)
                md.AppendLine("- Holds text");
            md.AppendLine();
        }
        md.AppendLine("`!` marks required attributes.");
        return md.ToString();
    }

    static string Overview(List<NamespaceEntry> namespaces)
    {
        var md = new StringBuilder();
        md.AppendLine("# Format catalog of OpenDocument");
        md.AppendLine();
        md.AppendLine("Generated by `tools/SpecTools` from the RELAX NG schema and part 3 of OpenDocument 1.3 (OASIS). Do not edit by hand;");
        md.AppendLine("regenerate with `dotnet run --project tools/SpecTools -- opendocument`.");
        md.AppendLine();
        md.AppendLine("Level 1 of the feature catalog: the elements the format has, with the names of their attributes. Level 2, what the");
        md.AppendLine("engine does with them, is [features/odf.md](../../features/odf.md).");
        md.AppendLine();
        md.AppendLine("| Prefix | Namespace | Elements | Attributes | Enum values | Sections |");
        md.AppendLine("|---|---|---:|---:|---:|---:|");
        foreach (var ns in namespaces)
            md.AppendLine($"| [{ns.Prefix}]({ns.Prefix}.md) | `{ns.Uri}` | {ns.Counts!.Elements:N0} | {ns.Counts.Attributes:N0} | {ns.Counts.EnumValues:N0} | {ns.Counts.SpecSections:N0} |");
        md.AppendLine($"| **Total** | | **{namespaces.Sum(n => n.Counts!.Elements):N0}** | **{namespaces.Sum(n => n.Counts!.Attributes):N0}** | **{namespaces.Sum(n => n.Counts!.EnumValues):N0}** | **{namespaces.Sum(n => n.Counts!.SpecSections):N0}** |");
        return md.ToString();
    }

    [GeneratedRegex(@"<h[1-6][^>]*>(.*?)</h[1-6]>", RegexOptions.Singleline)]
    private static partial Regex Heading();

    [GeneratedRegex("<[^>]+>")]
    private static partial Regex Tag();

    [GeneratedRegex(@"\s+")]
    private static partial Regex Spaces();

    [GeneratedRegex(@"^([0-9]+(?:\.[0-9]+)*) <([a-z0-9]+:[a-zA-Z0-9-]+)>$")]
    private static partial Regex ElementTitle();
}
