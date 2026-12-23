using System.Globalization;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Styles;

/// <summary>What a cell format puts in the place of a value's text (Excel's Range.CellControl.Type).</summary>
public enum CellControl : byte
{
    /// <summary>Nothing: the cell shows the text of its value.</summary>
    None,

    /// <summary>
    /// A check box for TRUE and FALSE, one in gray on the screen for a cell that is empty; numbers, texts and errors show
    /// as ever.
    /// </summary>
    CheckBox,

    /// <summary>A control of a newer Excel, which stays as the file has it; the cell shows the text of its value.</summary>
    Unknown,
}

/// <summary>
/// The controls the cell formats of a workbook name by a number, each a chain of property bags in a part of its own
/// (xl/featurePropertyBag/featurePropertyBag.xml, [MS-XLSX] 2.1.22 and 2.3.9): among the bags one lists the complements of
/// formats, each of those names the controls it brings, these the control of the cell, and that is a check box by the type
/// of its bag. A workbook gets the part with its first check box, on saving.
/// </summary>
sealed class CellControls
{
    public const string Relationship = "http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag";
    public const string ContentType = "application/vnd.ms-excel.featurepropertybag+xml";
    public static readonly XNamespace Bags = "http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag";

    /// <summary>The extension of a cell format that names its complement.</summary>
    public const string Uri = "{C7286773-470A-42A8-94C5-96B5CB345126}";

    /// <summary>What each complement brings, by its number.</summary>
    readonly List<CellControl> complements = [];

    /// <summary>How many of them the part has: what comes after them was added.</summary>
    int read;

    public static CellControls Read(byte[]? part)
    {
        var controls = new CellControls();
        if (Load(part) is not { } root)
            return controls;
        var bags = root.Elements().Where(e => e.Name.LocalName == "bag").ToList();
        foreach (var number in Complements(bags) is { } list ? Children(list, "bagId").Select(Number) : [])
            controls.complements.Add(Control(bags, Bag(bags, number)));
        controls.read = controls.complements.Count;
        return controls;
    }

    static XElement? Load(byte[]? part)
    {
        if (part == null)
            return null;
        try
        {
            using var stream = new MemoryStream(part, false);
            return XDocument.Load(stream).Root;
        }
        catch (System.Xml.XmlException)
        {
            return null;
        }
    }

    static IEnumerable<XElement> Children(XElement parent, string name) => parent.Elements().Where(e => e.Name.LocalName == name);

    static int Number(XElement element) => int.TryParse(element.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) ? number : -1;

    static XElement? Bag(List<XElement> bags, int number) => (uint)number < (uint)bags.Count ? bags[number] : null;

    static string? Type(XElement? bag) => (string?)bag?.Attribute("type");

    /// <summary>The bag another one names by a key.</summary>
    static XElement? Named(List<XElement> bags, XElement? bag, string key) =>
        bag == null ? null : Children(bag, "bagId").FirstOrDefault(e => (string?)e.Attribute("k") == key) is { } entry ? Bag(bags, Number(entry)) : null;

    /// <summary>The list of the complements formats name.</summary>
    static XElement? Complements(List<XElement> bags) =>
        bags.Find(b => Type(b) == "XFComplements") is { } all ? Children(all, "a").FirstOrDefault(e => (string?)e.Attribute("k") == "MappedFeaturePropertyBags") : null;

    static CellControl Control(List<XElement> bags, XElement? complement) =>
        Named(bags, complement, "XFControls") is not { } controls || Named(bags, controls, "CellControl") is not { } control ? CellControl.None
        : Type(control) == "Checkbox" ? CellControl.CheckBox : CellControl.Unknown;

    /// <summary>What a cell format's element says of a control.</summary>
    public CellControl Of(XElement format) =>
        Extension(format) is { } extension && Children(extension, "xfComplement").FirstOrDefault() is { } complement
        && int.TryParse((string?)complement.Attribute("i"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var number) && (uint)number < (uint)complements.Count
            ? complements[number] : CellControl.None;

    static XElement? Extension(XElement format) =>
        Children(format, "extLst").FirstOrDefault() is { } list ? Children(list, "ext").FirstOrDefault(e => string.Equals((string?)e.Attribute("uri"), Uri, StringComparison.OrdinalIgnoreCase)) : null;

    /// <summary>Makes a cell format's element one of a check box, or one without a control.</summary>
    public void Put(XElement format, bool box)
    {
        var space = format.Name.Namespace;
        if (Extension(format) is { } had)
        {
            var list = had.Parent!;
            had.Remove();
            if (!list.HasElements)
                list.Remove();
        }
        if (!box)
            return;
        var number = complements.IndexOf(CellControl.CheckBox);
        if (number < 0)
        {
            number = complements.Count;
            complements.Add(CellControl.CheckBox);
        }
        if (Children(format, "extLst").FirstOrDefault() is not { } extensions)
            format.Add(extensions = new XElement(space + "extLst"));
        extensions.Add(new XElement(space + "ext", new XAttribute("uri", Uri), new XAttribute(XNamespace.Xmlns + "xfpb", Bags.NamespaceName),
            new XElement(Bags + "xfComplement", new XAttribute("i", number.ToString(CultureInfo.InvariantCulture)))));
    }

    /// <summary>Whether formats name a complement the part does not have yet.</summary>
    public bool Changed => complements.Count > read;

    /// <summary>
    /// The part with the complement of the check boxes: the one Excel writes for a workbook that had none, else the
    /// workbook's own with the bags put behind its others.
    /// </summary>
    public byte[] Write(byte[]? part)
    {
        var root = Load(part);
        if (root == null || root.Name.LocalName != "FeaturePropertyBags")
            root = new XElement(Bags + "FeaturePropertyBags");
        var space = root.Name.Namespace;
        XElement Entry(string name, string? key, int number) => new(space + name, key == null ? null : new XAttribute("k", key), number.ToString(CultureInfo.InvariantCulture));
        var bags = Children(root, "bag").ToList();
        // The bags of the check box: those there are of a type are taken where nothing else is in them.
        int Ensure(string type, string? key, int number)
        {
            var at = bags.FindIndex(b => Type(b) == type && (key == null ? !b.HasElements : b.Elements().Count() == 1 && Children(b, "bagId").FirstOrDefault() is { } only
                && (string?)only.Attribute("k") == key && Number(only) == number));
            if (at >= 0)
                return at;
            bags.Add(new XElement(space + "bag", new XAttribute("type", type), key == null ? null : Entry("bagId", key, number)));
            root.Add(bags[^1]);
            return bags.Count - 1;
        }
        var complement = Ensure("XFComplement", "XFControls", Ensure("XFControls", "CellControl", Ensure("Checkbox", null, 0)));
        var list = Complements(bags);
        if (list == null)
        {
            if (bags.Find(b => Type(b) == "XFComplements") is not { } all)
                root.Add(all = new XElement(space + "bag", new XAttribute("type", "XFComplements"), new XAttribute("extRef", "XFComplementsMapperExtRef")));
            all.Add(list = new XElement(space + "a", new XAttribute("k", "MappedFeaturePropertyBags")));
        }
        for (var i = Children(list, "bagId").Count(); i < complements.Count; i++)
            list.Add(Entry("bagId", null, complement));
        return PackageParts.Bytes(new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), root));
    }
}
