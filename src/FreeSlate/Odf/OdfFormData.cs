using System.Globalization;
using System.Xml;
using System.Xml.Linq;
using System.Xml.XPath;

namespace FreeSlate.Odf;

/// <summary>
/// The data of the XForms models of a document (xforms:model): the nodes its bindings name, with what is calculated for them. A control bound
/// to a node shows that node's value, whatever it says of one itself. Data that lie elsewhere (xforms:instance src) are not fetched.
/// </summary>
sealed class OdfFormData(XElement body)
{
    static readonly XNamespace X = OdfNs.XForms;

    readonly List<XElement> models = [.. body.Descendants(X + "model")];
    readonly Dictionary<XElement, XDocument?> read = [];

    /// <summary>The nodes a list takes its entries from (form:xforms-list-source); null where it has entries of its own.</summary>
    public List<string>? Entries(XElement form) => (string?)form.Attribute(OdfNs.Form + "xforms-list-source") is { Length: > 0 } source && BindingOf(source) is { } binding ? [.. Nodes(binding).Select(Value)] : null;

    /// <summary>The value of the node a control is bound to (xforms:bind); null where it is bound to none.</summary>
    public string? Of(XElement form) => Bound(form) is { } node ? Value(node) : null;

    /// <summary>Gives the node a control is bound to another value, in the document's own data. False where it is bound to none.</summary>
    public bool Tell(XElement form, string value)
    {
        if (Bound(form) is not { } node || BindingOf((string)form.Attribute(X + "bind")!) is not { } binding || InstanceOf(ModelOf(binding)) is not { } instance)
            return false;
        Set(node, value);
        instance.ReplaceWith(new XElement(read[ModelOf(binding)]!.Root!));
        return true;
    }

    XObject? Bound(XElement form) => (string?)form.Attribute(X + "bind") is { Length: > 0 } id && BindingOf(id) is { } binding ? Nodes(binding).FirstOrDefault() : null;

    XElement? BindingOf(string id) => models.SelectMany(m => m.Descendants(X + "bind")).FirstOrDefault(b => (string?)b.Attribute("id") == id);

    static XElement ModelOf(XElement binding) => binding.Ancestors(X + "model").First();

    static XElement? InstanceOf(XElement model) => model.Element(X + "instance")?.Elements().FirstOrDefault();

    /// <summary>A model's data in a document of their own, where paths begin at their root, with everything calculated.</summary>
    XDocument? DataOf(XElement model)
    {
        if (!read.TryGetValue(model, out var data))
        {
            read[model] = data = InstanceOf(model) is { } instance ? new XDocument(new XElement(instance)) : null;
            foreach (var binding in data != null ? model.Descendants(X + "bind").Where(b => b.Attribute("calculate") != null) : [])
            {
                foreach (var node in Nodes(binding))
                {
                    if (node is XElement element && Evaluate(element, (string)binding.Attribute("calculate")!, binding) is { } result && (result is not IEnumerable<object> nodes || nodes.Any()))
                        Set(element, Text(result));
                }
            }
        }
        return data;
    }

    /// <summary>What a binding names, from the root of the data or from what the binding around it names.</summary>
    List<XObject> Nodes(XElement binding)
    {
        List<XObject> from = binding.Parent is { } around && around.Name == X + "bind" ? Nodes(around) : DataOf(ModelOf(binding)) is { Root: { } root } ? [root] : [];
        return (string?)binding.Attribute("nodeset") is not { Length: > 0 } path ? from
            : [.. from.OfType<XNode>().SelectMany(node => Evaluate(node, path, binding) is IEnumerable<object> found ? found.OfType<XObject>() : [])];
    }

    static object? Evaluate(XNode node, string path, XElement binding)
    {
        var names = new XmlNamespaceManager(new NameTable());
        foreach (var declared in binding.AncestorsAndSelf().Reverse().SelectMany(e => e.Attributes()).Where(a => a.IsNamespaceDeclaration && a.Name.LocalName != "xmlns"))
            names.AddNamespace(declared.Name.LocalName, declared.Value);
        try
        {
            return node.XPathEvaluate(path, names) switch { IEnumerable<object> found => found.ToList(), var single => single };
        }
        catch (Exception e) when (e is XPathException or ArgumentException or InvalidOperationException)
        {
            // The functions XForms has beyond those of XPath are not known: what the file has as the value stays.
            return null;
        }
    }

    static string Text(object value) => value switch
    {
        bool truth => truth ? "true" : "false",
        double number => double.IsNaN(number) ? "NaN" : OdfUnits.Text(number, 15),
        IEnumerable<object> nodes => nodes.OfType<XObject>().Select(Value).FirstOrDefault() ?? "",
        _ => value.ToString() ?? "",
    };

    static string Value(XObject node) => node switch { XElement element => element.Value, XAttribute attribute => attribute.Value, XText text => text.Value, _ => "" };

    static void Set(XObject node, string value)
    {
        switch (node)
        {
            // What it holds beside its own words stays.
            case XElement element when !element.HasElements:
                element.Value = value;
                break;
            case XAttribute attribute:
                attribute.Value = value;
                break;
            case XText text:
                text.Value = value;
                break;
        }
    }
}
