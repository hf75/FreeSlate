using System.Xml.Linq;

namespace XlsxCheck.Binary;

/// <summary>
/// The values attributes have where they are not written, from the schemas of the format (spec/ecma-376 and spec/ms-xsd):
/// markup that says such a value and markup that is silent say the same.
/// </summary>
static class SchemaDefaults
{
    static readonly Lazy<Dictionary<(string Element, string Attribute), HashSet<string>>> Known = new(Read);

    /// <summary>Whether an element that lacks the attribute has this value.</summary>
    public static bool Is(string element, string attribute, string value)
    {
        var at = attribute.IndexOf(':');
        if (at >= 0)
            attribute = attribute[(at + 1)..];
        return Known.Value.TryGetValue((element, attribute), out var values) && values.Contains(value switch { "false" => "0", "true" => "1", _ => value });
    }

    static Dictionary<(string, string), HashSet<string>> Read()
    {
        var spec = Path.Combine(Repo.Data, "spec");
        List<string> files = [Path.Combine(spec, "ecma-376", "part4", "xsd-transitional", "sml.xsd"), .. Directory.GetFiles(Path.Combine(spec, "ms-xsd"), "x*.xsd")];
        var roots = files.Select(f => XDocument.Load(f).Root!).ToList();
        static string Local(string? name) => name == null ? "" : name[(name.IndexOf(':') + 1)..];

        // A type's own attributes with a default, those of its groups and of the type it extends.
        var types = new Dictionary<string, XElement>(StringComparer.Ordinal);
        var groups = new Dictionary<string, XElement>(StringComparer.Ordinal);
        foreach (var definition in roots.SelectMany(r => r.Elements()))
        {
            if ((string?)definition.Attribute("name") is not { } name)
                continue;
            if (definition.Name.LocalName == "complexType")
                types.TryAdd(name, definition);
            else if (definition.Name.LocalName == "attributeGroup")
                groups.TryAdd(name, definition);
        }
        IEnumerable<(string Name, string Value)> Attributes(XElement type, int depth)
        {
            foreach (var part in type.Descendants())
            {
                if (part.Ancestors().TakeWhile(a => a != type).Any(a => a.Name.LocalName == "element"))
                    continue;
                if (part.Name.LocalName == "attribute" && part.Attribute("default") is { } value)
                    yield return (Local((string?)part.Attribute("name") ?? (string?)part.Attribute("ref")), value.Value switch { "false" => "0", "true" => "1", var v => v });
                else if (depth < 4 && part.Name.LocalName == "attributeGroup" && groups.TryGetValue(Local((string?)part.Attribute("ref")), out var group))
                {
                    foreach (var one in Attributes(group, depth + 1))
                        yield return one;
                }
                else if (depth < 4 && part.Name.LocalName == "extension" && types.TryGetValue(Local((string?)part.Attribute("base")), out var based))
                {
                    foreach (var one in Attributes(based, depth + 1))
                        yield return one;
                }
            }
        }
        var known = new Dictionary<(string, string), HashSet<string>>();
        foreach (var element in roots.SelectMany(r => r.Descendants()).Where(e => e.Name.LocalName == "element"))
        {
            if ((string?)element.Attribute("name") is not { } name)
                continue;
            var type = element.Elements().FirstOrDefault(e => e.Name.LocalName == "complexType") ?? types.GetValueOrDefault(Local((string?)element.Attribute("type")));
            foreach (var (attribute, value) in type == null ? [] : Attributes(type, 0))
            {
                if (!known.TryGetValue((name, attribute), out var values))
                    known[(name, attribute)] = values = new HashSet<string>(StringComparer.Ordinal);
                values.Add(value);
            }
        }
        return known;
    }
}
