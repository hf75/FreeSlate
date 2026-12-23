using System.Xml.Linq;

namespace FreeSlate.Xlsx.XmlData;

/// <summary>
/// Whether a document fits its schemas, as far as the result of an import tells it: elements and attributes that are not
/// known, that are missing, come too often or in another order, and values that are none of their type.
/// </summary>
static class XmlChecker
{
    const string Instance = "http://www.w3.org/2001/XMLSchema-instance";

    public static bool Fits(SchemaSet schemas, SchemaNode node, XElement element, bool date1904)
    {
        if (element.Name != node.Name)
            return false;
        if (node.Declaration == null || schemas.IsOpen(node))
            return true;
        var content = schemas.Content(node);
        foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.NamespaceName != Instance && a.Name.Namespace != XNamespace.Xml))
        {
            if (content.Find(c => c.IsAttribute && c.Name == attribute.Name) is not { } known || !Holds(schemas, known, attribute.Value, date1904))
                return false;
        }
        if (content.Exists(c => c is { IsAttribute: true, Required: true } && element.Attribute(c.Name) == null))
            return false;
        if ((string?)element.Attribute(XName.Get("nil", Instance)) is "true" or "1")
            return !element.HasElements && element.Value.Length == 0;
        var seen = new HashSet<XName>();
        var place = 0;
        foreach (var child in element.Elements())
        {
            var at = content.FindIndex(c => !c.IsAttribute && c.Name == child.Name);
            if (at < 0 || !seen.Add(child.Name) && !content[at].Repeats || !content[at].Loose && at < place || !Fits(schemas, content[at], child, date1904))
                return false;
            if (!content[at].Loose)
                place = at;
        }
        if (content.Exists(c => c is { IsAttribute: false, Required: true } && !seen.Contains(c.Name)))
            return false;
        return element.HasElements || content.Exists(c => !c.IsAttribute) || Holds(schemas, node, element.Value, date1904);
    }

    static bool Holds(SchemaSet schemas, SchemaNode node, string text, bool date1904)
    {
        if (schemas.TypeOf(node) is not { } type)
            return text.AsSpan().Trim().Length == 0;
        if (schemas.Choices(node) is { Count: > 0 } choices && !choices.Contains(text.Trim()))
            return false;
        return schemas.IsMany(node) || XmlValue.Of(type, text, date1904).Fits;
    }
}
