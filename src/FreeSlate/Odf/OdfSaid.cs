using System.Xml.Linq;

namespace FreeSlate.Odf;

/// <summary>
/// What letters or paragraphs look like, in parts that belong together (a line's kind, width and color, a language and its country),
/// each of them said: two such looks can be told apart part by part, and a style says no more than what differs from the one it stands on.
/// </summary>
sealed class OdfSaid
{
    readonly Dictionary<string, (string Key, XObject[] Said)> parts = new(StringComparer.Ordinal);

    /// <summary>Says a part: its attributes, and the elements that belong to it.</summary>
    public void Say(string part, params IEnumerable<XObject?> said)
    {
        var all = said.OfType<XObject>().ToArray();
        parts[part] = (string.Join('|', all.Select(o => o is XElement e ? e.ToString(SaveOptions.DisableFormatting) : o.ToString())), all);
    }

    public bool Any => parts.Count > 0;

    /// <summary>Whether a part is said at all.</summary>
    public bool Says(string part) => parts.ContainsKey(part);

    /// <summary>What an attribute of a part says.</summary>
    public XAttribute? Said(string part, XName name) => parts.TryGetValue(part, out var known) ? known.Said.OfType<XAttribute>().FirstOrDefault(a => a.Name == name) : null;

    /// <summary>Whether a part is said alike in both looks, or in neither.</summary>
    public bool Alike(OdfSaid other, string part) => parts.GetValueOrDefault(part).Key == other.parts.GetValueOrDefault(part).Key;

    /// <summary>
    /// The distances above and below a paragraph, and that they fall away between alike ones: LibreOffice keeps them as one, and a style
    /// that says a part of them has the usual ones for the others, not those of the style it stands on (measured with it).
    /// </summary>
    static readonly string[] Distances = ["above", "below", "contextual"];

    /// <summary>The parts that are said otherwise than in what is known without them.</summary>
    public OdfSaid Less(OdfSaid known)
    {
        var apart = Distances.Any(part => Says(part) && !Alike(known, part));
        return Where(part => !Alike(known, part) || apart && Distances.Contains(part));
    }

    /// <summary>The parts of some names.</summary>
    public OdfSaid Where(Func<string, bool> wanted)
    {
        var result = new OdfSaid();
        foreach (var (part, said) in parts)
        {
            if (wanted(part))
                result.parts[part] = said;
        }
        return result;
    }

    /// <summary>This look with the parts another says in place of its own.</summary>
    public OdfSaid With(OdfSaid over)
    {
        if (!over.Any)
            return this;
        var result = Where(_ => true);
        foreach (var (part, said) in over.parts)
            result.parts[part] = said;
        return result;
    }

    /// <summary>The element that says it all; null where there is nothing to say.</summary>
    public XElement? Element(XName name)
    {
        var said = parts.Values.SelectMany(p => p.Said).ToList();
        return said.Count == 0 ? null : new XElement(name, said.OfType<XAttribute>().Select(a => new XAttribute(a)), said.OfType<XElement>().Select(e => new XElement(e)));
    }
}
