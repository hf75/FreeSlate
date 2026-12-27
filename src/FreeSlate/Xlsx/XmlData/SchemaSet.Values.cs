using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;

namespace FreeSlate.Xlsx.XmlData;

// What texts the types of a schema take: those of the language itself, and the schema's own with their lists of values, patterns, lengths and bounds.
sealed partial class SchemaSet
{
    /// <summary>Whether a text is what the schema lets an element or attribute hold. One without a text takes what the schema gives it by default.</summary>
    public bool Allows(SchemaNode node, string text)
    {
        if (node.Declaration is not { } declaration)
            return true;
        if (text.Length == 0 && !node.IsAttribute && (declaration.Attribute("default") ?? declaration.Attribute("fixed")) != null)
            return true;
        if ((string?)declaration.Attribute("fixed") is { } wanted && !Same(wanted, text))
            return false;
        if (declaration.Element(XName.Get("simpleType", Xsd)) is { } simple)
            return IsOf(simple, text, 0);
        if (declaration.Element(XName.Get("complexType", Xsd)) is { } complex)
            return Holds(complex, text, 0);
        return declaration.Attribute("type") == null || IsOf(Resolved(declaration, (string?)declaration.Attribute("type")), text, 0);
    }

    static bool Same(string one, string other) => one.Trim() == other.Trim()
        || double.TryParse(one, NumberStyles.Float, CultureInfo.InvariantCulture, out var a) && double.TryParse(other, NumberStyles.Float, CultureInfo.InvariantCulture, out var b) && a == b;

    /// <summary>A type of elements around others has room for blanks between them, and for more only where it says so.</summary>
    bool Holds(XElement complex, string text, int depth)
    {
        if (complex.Element(XName.Get("simpleContent", Xsd))?.Elements().FirstOrDefault(e => e.Name.LocalName is "extension" or "restriction") is { } content)
            return IsOf(Resolved(content, (string?)content.Attribute("base")), text, depth + 1) && Keeps(content, text);
        return text.AsSpan().Trim().Length == 0 || (string?)complex.Attribute("mixed") is "true" or "1" || (string?)complex.Element(XName.Get("complexContent", Xsd))?.Attribute("mixed") is "true" or "1";
    }

    bool IsOf(XName? type, string text, int depth)
    {
        if (type == null || depth > MaxSteps)
            return true;
        if (type.NamespaceName == Xsd)
            return XmlValue.Fits(type.LocalName, text);
        return Find("simpleType", type) is { } simple ? IsOf(simple.Declaration, text, depth + 1) : Find("complexType", type) is not { } complex || Holds(complex.Declaration, text, depth + 1);
    }

    bool IsOf(XElement simple, string text, int depth)
    {
        if (depth > MaxSteps)
            return true;
        // The types a list, a choice or a restriction is made of stand in an attribute or within.
        IEnumerable<Func<string, bool>> Made(XElement at, string attribute) =>
            ((string?)at.Attribute(attribute) ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Select(name => new Func<string, bool>(t => IsOf(Resolved(at, name), t, depth + 1)))
                .Concat(at.Elements(XName.Get("simpleType", Xsd)).Select(inner => new Func<string, bool>(t => IsOf(inner, t, depth + 1))));

        if (simple.Element(XName.Get("list", Xsd)) is { } list)
            return Made(list, "itemType").FirstOrDefault() is not { } item || text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).All(item);
        if (simple.Element(XName.Get("union", Xsd)) is { } union)
            return Made(union, "memberTypes").Any(fits => fits(text));
        return simple.Element(XName.Get("restriction", Xsd)) is not { } restriction || Made(restriction, "base").FirstOrDefault()?.Invoke(text) != false && Keeps(restriction, text);
    }

    /// <summary>Whether a text keeps to what a restriction adds to its base.</summary>
    static bool Keeps(XElement restriction, string text)
    {
        var (values, patterns) = ((bool?)null, (bool?)null);
        foreach (var facet in restriction.Elements().Where(e => e.Name.NamespaceName == Xsd))
        {
            if ((string?)facet.Attribute("value") is not { } value)
                continue;
            var limit = int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) ? number : 0;
            switch (facet.Name.LocalName)
            {
                case "enumeration":
                    values = values == true || Same(value, text);
                    break;
                case "pattern":
                    patterns = patterns == true || Matches(value, text.Trim());
                    break;
                case "length" when text.Length != limit:
                case "minLength" when text.Length < limit:
                case "maxLength" when text.Length > limit:
                case "minInclusive" when Order(text, value) < 0:
                case "minExclusive" when Order(text, value) <= 0:
                case "maxInclusive" when Order(text, value) > 0:
                case "maxExclusive" when Order(text, value) >= 0:
                case "totalDigits" when text.Trim().TrimStart('+', '-').TrimStart('0').Replace(".", "", StringComparison.Ordinal).Length > limit:
                case "fractionDigits" when text.Trim() is var written && written.Contains('.') && written.TrimEnd('0').Length - written.IndexOf('.') - 1 > limit:
                    return false;
            }
        }
        return values != false && patterns != false;
    }

    /// <summary>How two values follow each other: numbers by their size, days and times as they are written.</summary>
    static int Order(string one, string other) =>
        double.TryParse(one, NumberStyles.Float, CultureInfo.InvariantCulture, out var a) && double.TryParse(other, NumberStyles.Float, CultureInfo.InvariantCulture, out var b) ? a.CompareTo(b)
            : string.CompareOrdinal(one.Trim(), other.Trim());

    /// <summary>
    /// Whether the whole text is one of a pattern. The language of schemas has no anchors and two classes of its own, for the first and the further signs of
    /// a name. A pattern that cannot be read lets everything through.
    /// </summary>
    static bool Matches(string pattern, string text)
    {
        var written = new StringBuilder("\\A(?:");
        var isClass = false;
        for (var i = 0; i < pattern.Length; i++)
        {
            var c = pattern[i];
            if (c == '\\' && i + 1 < pattern.Length)
            {
                var next = pattern[++i];
                _ = next switch
                {
                    'i' when isClass => written.Append("\\p{L}_:"),
                    'c' when isClass => written.Append("\\p{L}\\p{N}\\p{M}._:\\-"),
                    'i' => written.Append("[\\p{L}_:]"),
                    'c' => written.Append("[\\p{L}\\p{N}\\p{M}._:\\-]"),
                    'I' => written.Append("[^\\p{L}_:]"),
                    'C' => written.Append("[^\\p{L}\\p{N}\\p{M}._:\\-]"),
                    'd' => written.Append("\\p{Nd}"),
                    _ => written.Append(c).Append(next),
                };
                continue;
            }
            isClass = c == '[' || c != ']' && isClass;
            if (c is '^' or '$' && !isClass)
                written.Append('\\');
            written.Append(c);
        }
        return Functions.IsMatch(written.Append(")\\z").ToString(), text) ?? true;
    }
}
