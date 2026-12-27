using System.Xml.Linq;

namespace FreeSlate.Xlsx.XmlData;

/// <summary>
/// Whether a document fits its schemas, as the result of an import and of an export tells it: elements and attributes that are not
/// known, that are missing, come too often or in another order, and values that are none of their type.
/// </summary>
static class XmlChecker
{
    const string Instance = "http://www.w3.org/2001/XMLSchema-instance";

    public static bool Fits(SchemaSet schemas, SchemaNode node, XElement element)
    {
        if (element.Name != node.Name)
            return false;
        if (node.Declaration == null || schemas.Of(node) is not { IsOpen: false } inside)
            return true;
        foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name.NamespaceName != Instance && a.Name.Namespace != XNamespace.Xml))
        {
            if (inside.Nodes.Find(c => c.IsAttribute && c.Name == attribute.Name) is not { } known ? !inside.TakesAttributes : !schemas.Allows(known, attribute.Value))
                return false;
        }
        if (inside.Nodes.Exists(c => c is { IsAttribute: true, Required: true } && element.Attribute(c.Name) == null))
            return false;
        if ((string?)element.Attribute(XName.Get("nil", Instance)) is "true" or "1")
            return node.Nillable && !element.HasElements && element.Value.Length == 0;
        var children = element.Elements().ToList();
        if (inside.Whole == null ? children.Count > 0 : !inside.Whole.IsMet([.. children.Select(c => c.Name)]))
            return false;
        // What stands for anything has no declaration here.
        if (children.Exists(c => inside.Nodes.Find(n => !n.IsAttribute && n.Name == c.Name) is { } known && !Fits(schemas, known, c)))
            return false;
        return schemas.Allows(node, inside.Whole == null ? element.Value : string.Concat(element.Nodes().OfType<XText>().Select(n => n.Value)));
    }
}
