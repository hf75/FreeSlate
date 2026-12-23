using System.Xml.Linq;

namespace FreeSlate.Xlsx.Rich;

/// <summary>What the markup of a sheet says of rich values beside the cells.</summary>
static class RichMarkup
{
    /// <summary>The extension of a sheet's view that says whether the icons of data types show, as Excel writes it ([MS-XLSX] 2.4.108 has the element, but not the extension's name).</summary>
    const string IconsUri = "{77bfe23e-c014-4d31-8a63-9c772dbf06b6}";

    static readonly XNamespace Icons = "http://schemas.microsoft.com/office/spreadsheetml/2023/showDataTypeIcons";

    static XElement? List(XElement? view) => view?.Elements().FirstOrDefault(e => e.Name.LocalName == "extLst");

    static XElement? Icon(XElement? view) => List(view)?.Elements().SelectMany(e => e.Elements(Icons + "showDataTypeIcons")).FirstOrDefault();

    /// <summary>Whether a sheet's view shows the icons of data types.</summary>
    public static bool ShowsIcons(XElement? view) => (string?)Icon(view)?.Attribute("visible") is not ("0" or "false");

    /// <summary>Shows the icons of data types in a sheet's view, or hides them.</summary>
    public static void ShowIcons(XElement view, bool visible)
    {
        if (Icon(view) is { Parent: { } had })
        {
            var list = had.Parent!;
            had.Remove();
            if (!list.HasElements)
                list.Remove();
        }
        if (visible)
            return;
        var name = view.Name.Namespace;
        if (List(view) is not { } extensions)
            view.Add(extensions = new XElement(name + "extLst"));
        extensions.Add(new XElement(name + "ext", new XAttribute("uri", IconsUri), new XAttribute(XNamespace.Xmlns + "xlsdti", Icons.NamespaceName),
            new XElement(Icons + "showDataTypeIcons", new XAttribute("visible", "0"))));
    }
}
