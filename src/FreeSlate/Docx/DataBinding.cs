using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;
using System.Xml.XPath;
using FreeSlate.Opc;

namespace FreeSlate.Docx;

/// <summary>
/// Data-bound content controls (w:dataBinding, catalog: sdt.dataBinding, package.customXml): Word refreshes their text
/// from the bound custom XML part when it opens a document, so the printed text is the node's value, not the text the
/// document stored (measured with docx/local/binding: a plain text control, a date control formatted by its
/// w:dateFormat and w:lid, a control bound to the core properties; a node that does not exist keeps the stored text).
/// A picture control (w:picture) binds its picture, not text: it keeps the picture it stores
/// (docx/external/libreoffice/extras-ooxmlexport/sdt-picture-databinding: a node of base64 data, the stored picture
/// the same). A control of formatted text (w15:dataBinding) has a sum over its data beside the binding, and keeps what
/// the document stored as long as the sum is right (see IsCurrent).
/// </summary>
public sealed class DataBinding
{
    readonly OpcPackage package;
    readonly string main;
    readonly Func<string, XDocument> load;

    /// <summary>
    /// How many steps one path may make through the data, and all of them where a file is only looked at once: paths that go on without end find nothing, and the
    /// controls keep what the document stored.
    /// </summary>
    const long Furthest = 50_000_000, All = 100_000_000;

    long left = long.MaxValue;

    /// <summary>Whether a path went on without end, so that nobody can say what its control shows.</summary>
    internal bool IsSpent { get; private set; }

    /// <summary>The sums over the parts of data met so far; null where the document may still change.</summary>
    readonly Dictionary<string, string>? sums;

    public DataBinding(DocumentContext context) => (package, main, load) = (context.Package, context.MainPart, context.Load);

    /// <summary>The data of a package whose document is not read otherwise, and which does not change.</summary>
    /// <param name="load">Gives a part as XML.</param>
    internal DataBinding(OpcPackage package, string main, Func<string, XDocument> load) =>
        (this.package, this.main, this.load, left, sums) = (package, main, load, All, new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase));

    /// <summary>The data store items by their ids: the custom XML parts and the package's properties, with the parts they are.</summary>
    Dictionary<string, (string? Part, XDocument Data)>? items;

    static readonly XNamespace W15 = "http://schemas.microsoft.com/office/word/2012/wordml";

    /// <summary>
    /// The sum over the data of a control with formatted text (w16sdtdh:storeItemChecksum, [MS-DOCX] 5.7): the four bytes of the sum of
    /// [MS-OSHARED] 2.4.3 over the bytes of the data's part, as base64 (found out with documents Word made).
    /// </summary>
    internal static readonly XName Sum = XName.Get("storeItemChecksum", "http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash");

    /// <summary>What a plain text control bound to an empty node shows, in the paragraph style's format (see Text).</summary>
    public const string Empty = "     ";

    static readonly Regex Prefix = new("xmlns:([\\w.-]+)\\s*=\\s*(?:'([^']*)'|\"([^\"]*)\")", RegexOptions.Compiled);

    /// <summary>The text a bound content control shows, or null where it is not bound or its node does not exist.</summary>
    public string? Text(XElement sdtPr)
    {
        if (sdtPr.Element(Wml.W14 + "checkbox") != null)
            return Box(sdtPr)?.Sign;
        var value = Value(sdtPr);
        // Formatted text is kept in the data as a document of its own, and as the document stored it; where that is a placeholder, the
        // data take its place also with the right sum (Word 365).
        var formatted = IsFormatted(sdtPr);
        if (value != null && formatted && (IsCurrent(sdtPr) && !sdtPr.ShowsPlaceholder() || value.Contains("<pkg:package", StringComparison.Ordinal)))
            return null;
        // An empty node leaves a control showing its placeholder as it is (measured with docx/local/bindempty: the
        // placeholder text stays, without w:showingPlcHdr the control is empty; docx/external/poi/60316).
        if (value == null || value.Length == 0 && sdtPr.ShowsPlaceholder())
            return null;
        // One with a placeholder of the glossary shows that placeholder's text (Word's PDF of docx/external/libreoffice/
        // extras-ooxmlexport/fdo67013: a header's control bound to an empty title, its own text "Sample Doc 002",
        // prints "[Type the document title]").
        if (value.Length == 0 && sdtPr.Child("placeholder")?.Child("docPart").Val() is { Length: > 0 } partName
            && Placeholders().GetValueOrDefault(partName) is { Length: > 0 } placeholder)
            return placeholder;
        // A plain text control left empty shows five spaces (Word's PDF of docx/local/bindempty: "Empty without
        // placeholder:" and seven spaces to the line's end; docx/external/libreoffice/extras-ooxmlexport/sdt-2-run: an
        // empty subject 12.6 pt of Calibri 11 before "third"), and so does one of formatted text.
        if (value.Length == 0 && (formatted || sdtPr.Child("text") != null))
            return Empty;
        // Line feeds break the line in a plain text control of several lines (w:text w:multiLine), elsewhere they are
        // dropped, no space in their place (docx/external/libreoffice/extras-ooxmlexport/tdf81507: a description of
        // four lines bound four times, as multiLine 1, multiLine 0, w:text alone and a rich text control).
        value = sdtPr.Child("text")?.Attr("multiLine") is "1" or "true" or "on"
            ? value.Replace("\r\n", "\n").Replace('\r', '\n')
            : value.Replace("\r", "").Replace("\n", "");
        // A date shows in the control's format and language, but one whose data are its text as they say it (documents Word made with
        // w:storeMappedDataAs text); list controls their entry's display text.
        if (sdtPr.Child("date") is { } date && date.Child("storeMappedDataAs").Val() != "text")
        {
            if (!DateTime.TryParse(value, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var when))
                return value;
            var culture = CultureInfo.InvariantCulture;
            try
            {
                if (date.Child("lid").Val() is { Length: > 0 } lid)
                    culture = CultureInfo.GetCultureInfo(lid);
            }
            catch (CultureNotFoundException) { }
            var format = date.Child("dateFormat").Val();
            return string.IsNullOrEmpty(format) ? when.ToString("d", culture) : when.ToString(format, culture);
        }
        if ((sdtPr.Child("dropDownList") ?? sdtPr.Child("comboBox")) is { } list
            && list.Elements(Wml.W + "listItem").FirstOrDefault(i => i.Attr("value") == value) is { } item)
            return item.Attr("displayText") ?? value;
        return value;
    }

    /// <summary>
    /// The sign a bound check box shows and its font, where its data say another state than the document stored; null where it shows what
    /// is stored. Word takes "true" and "1" for checked and all else for not ("TRUE", "True", "on", "-1", " true ", nothing), and writes
    /// the sign in the control's own format, in MS Gothic where it says no font (Word 365 with documents of a control each).
    /// </summary>
    internal (string Sign, string Font)? Box(XElement sdtPr)
    {
        if (sdtPr.Element(Wml.W14 + "checkbox") is not { } box || Value(sdtPr) is not { } value)
            return null;
        var on = value is "true" or "1";
        if (on == (string?)box.Element(Wml.W14 + "checked")?.Attribute(Wml.W14 + "val") is "1" or "true" or "on")
            return null;
        var state = box.Element(Wml.W14 + (on ? "checkedState" : "uncheckedState"));
        var font = (string?)state?.Attribute(Wml.W14 + "font") ?? "MS Gothic";
        if (!int.TryParse((string?)state?.Attribute(Wml.W14 + "val"), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var sign) || sign is <= 0 or (>= 0xD800 and <= 0xDFFF) or > 0x10FFFF)
            sign = on ? 0x2612 : 0x2610;
        // The signs of a font of symbols have a place of their own.
        if (sign < 0x100 && font is "Wingdings" or "Wingdings 2" or "Wingdings 3" or "Webdings" or "Symbol")
            sign |= 0xF000;
        return (char.ConvertFromUtf32(sign), font);
    }

    /// <summary>A format with the font of a check box's sign.</summary>
    internal static RunFormat InFont(RunFormat format, string font)
    {
        format = format.Clone();
        (format.Ascii, format.HAnsi, format.EastAsia, format.ComplexScript) = (font, font, font, font);
        (format.AsciiTheme, format.HAnsiTheme, format.EastAsiaTheme, format.ComplexScriptTheme) = (null, null, null, null);
        return format;
    }

    /// <summary>What the node says a control is bound to; null where it is not bound, or to a node that does not exist.</summary>
    internal string? Value(XElement sdtPr) => Bound(sdtPr)?.Value;

    /// <summary>Whether a control holds formatted text that its data have too: bound by w15:dataBinding, and none that repeats what is in it.</summary>
    internal static bool IsFormatted(XElement sdtPr) => sdtPr.Child("dataBinding") == null && sdtPr.Element(W15 + "dataBinding") != null && sdtPr.Element(W15 + "repeatingSection") == null;

    /// <summary>The binding of a control with formatted text.</summary>
    internal static XElement? Formatted(XElement sdtPr) => IsFormatted(sdtPr) ? sdtPr.Element(W15 + "dataBinding") : null;

    /// <summary>
    /// Whether what the document stored for a control with formatted text is still what its data say: the sum beside the binding is right
    /// for them. Else Word reads them again, also where the texts are the same (Word 365 with documents of a control each: no sum, a wrong
    /// one, a right one with another text, which it keeps).
    /// </summary>
    internal bool IsCurrent(XElement sdtPr) => SumOf(sdtPr) is { } sum && (string?)Formatted(sdtPr)?.Attribute(Sum) == sum;

    /// <summary>The sum over the data a control is bound to, as a document says it; null without data of a part.</summary>
    internal string? SumOf(XElement sdtPr)
    {
        if (Bound(sdtPr) is not { Part: { } part })
            return null;
        if (sums?.TryGetValue(part, out var known) == true)
            return known;
        Span<byte> sum = stackalloc byte[4];
        System.Buffers.Binary.BinaryPrimitives.WriteUInt32LittleEndian(sum, Xlsx.Xls.ChartSums.Sum(package.ReadBytes(part)));
        var said = Convert.ToBase64String(sum);
        sums?.Add(part, said);
        return said;
    }

    /// <summary>
    /// The id of the data a control takes its value from, where its binding names none that are there and other data have such a node too;
    /// null for all others. Word takes now these, now those (Word 365 with docx/external/libreoffice/extras-ooxmlexport/tdf147724, opened
    /// 24 times: 16 times those of the first relationship, and when saving writes the id).
    /// </summary>
    internal string? Unsure(XElement sdtPr)
    {
        var binding = sdtPr.Child("dataBinding") ?? Formatted(sdtPr);
        if (binding?.Attr("xpath") is not { Length: > 0 } xpath || sdtPr.Child("picture") != null || binding.Attr("storeItemID") is { } store && Items().ContainsKey(store.Trim().ToUpperInvariant()))
            return null;
        var ids = Items().Where(i => Evaluate(i.Value.Data, xpath, binding.Attr("prefixMappings")) != null).Select(i => i.Key).Take(2).ToList();
        return ids.Count == 2 ? ids[0] : null;
    }

    /// <summary>The value of the node a control is bound to, and the part it is in.</summary>
    (string Value, string? Part)? Bound(XElement sdtPr)
    {
        var binding = sdtPr.Child("dataBinding") ?? Formatted(sdtPr);
        if (binding?.Attr("xpath") is not { Length: > 0 } xpath || sdtPr.Child("picture") != null)
            return null;
        // A binding without a data store item takes the first custom XML part, in the order the document's
        // relationships list them, in which the node exists (Word's PDF of docx/external/libreoffice/extras-ooxmlexport/
        // tdf147724: "HERUNTERLADEN" from item2, listed before item1, whose node says "ABC"); so does one naming an item
        // that is not there (Word 365 with a document of one control: it shows the data and writes the id of their item).
        var store = binding.Attr("storeItemID");
        var all = Items();
        IEnumerable<(string? Part, XDocument Data)> sources = !string.IsNullOrWhiteSpace(store) && all.TryGetValue(store.Trim().ToUpperInvariant(), out var named) ? [named] : all.Values;
        foreach (var (part, data) in sources)
        {
            if (Evaluate(data, xpath, binding.Attr("prefixMappings")) is { } value)
                return (value, part);
        }
        return null;
    }

    /// <summary>
    /// The value of the node an XPath finds in a data store item, or null. Without w:prefixMappings a prefix names the
    /// item's namespaces in their order, ns0 its root's, as Word writes them (Word's PDF of docx/external/libreoffice/
    /// extras-ooxmlexport/tdf151912: /ns0:BlogPostInfo/ns0:PostTitle finds the title in a part whose root has a default
    /// namespace); with one, also an empty one, a prefix it does not declare finds nothing (Word 365).
    /// </summary>
    string? Evaluate(XDocument document, string xpath, string? mappings)
    {
        if (left <= 0)
        {
            IsSpent = true;
            return null;
        }
        var most = Math.Min(left, Furthest);
        var steps = new BoundedNavigator.Steps(most);
        var found = Evaluate(document, xpath, mappings, steps);
        IsSpent |= steps.Left < 0;
        left -= most - steps.Left;
        return found;
    }

    static string? Evaluate(XDocument document, string xpath, string? mappings, BoundedNavigator.Steps steps)
    {
        var namespaces = new XmlNamespaceManager(new NameTable());
        foreach (Match m in Prefix.Matches(mappings ?? ""))
            namespaces.AddNamespace(m.Groups[1].Value, m.Groups[2].Success ? m.Groups[2].Value : m.Groups[3].Value);
        var elements = mappings == null ? document.Root?.DescendantsAndSelf() ?? [] : [];
        var uris = elements.Select(e => e.Name.NamespaceName).Where(u => u.Length > 0).Distinct().ToList();
        foreach (Match m in Undeclared.Matches(xpath))
        {
            var prefix = m.Groups[1].Value;
            if (namespaces.LookupNamespace(prefix) == null && prefix.StartsWith("ns", StringComparison.Ordinal)
                && int.TryParse(prefix.AsSpan(2), NumberStyles.None, CultureInfo.InvariantCulture, out var k) && k < uris.Count)
                namespaces.AddNamespace(prefix, uris[k]);
        }
        try
        {
            steps.Take(elements.Count());
            var value = new BoundedNavigator(document.CreateNavigator(), steps).Evaluate(xpath, namespaces) is XPathNodeIterator found && found.MoveNext() ? found.Current?.UnderlyingObject switch
            {
                XElement element => element.Value,
                XAttribute attribute => attribute.Value,
                XText text => text.Value,
                _ => null,
            } : null;
            steps.Take((value?.Length ?? 0) / 16);
            return value;
        }
        catch (Exception e) when (e is XPathException or ArgumentException or InvalidOperationException)
        {
            return null;
        }
    }

    static readonly Regex Undeclared = new("(?<![\\w.-])([A-Za-z_][\\w.-]*):(?=[A-Za-z_*])", RegexOptions.Compiled);

    /// <summary>The texts of the glossary's building blocks (w:docPart) by their names.</summary>
    Dictionary<string, string>? placeholders;

    Dictionary<string, string> Placeholders()
    {
        if (placeholders != null)
            return placeholders;
        placeholders = new Dictionary<string, string>(StringComparer.Ordinal);
        if (package.FirstRelationship(main, "glossaryDocument")?.Target is not { } glossary || !package.Exists(glossary))
            return placeholders;
        foreach (var part in load(glossary).Descendants(Wml.W + "docPart"))
        {
            if (part.Child("docPartPr")?.Child("name").Val() is { Length: > 0 } name)
                placeholders.TryAdd(name, string.Concat(part.Child("docPartBody")?.Descendants(Wml.W + "t").Select(t => t.Value) ?? []));
        }
        return placeholders;
    }

    Dictionary<string, (string? Part, XDocument Data)> Items()
    {
        if (items != null)
            return items;
        items = new Dictionary<string, (string?, XDocument)>(StringComparer.Ordinal);
        foreach (var rel in package.Relationships(main).Where(r => r.Is("customXml") && !r.External && package.Exists(r.Target)))
        {
            var props = package.FirstRelationship(rel.Target, "customXmlProps")?.Target;
            if (props == null || !package.Exists(props))
                continue;
            var id = load(props).Root?.Attributes().FirstOrDefault(a => a.Name.LocalName == "itemID")?.Value;
            if (id != null)
                items.TryAdd(id.Trim().ToUpperInvariant(), (rel.Target, load(rel.Target)));
        }
        // The package's core and extended properties have ids of their own.
        foreach (var (id, type) in new[] { ("{6C3C8BC8-F283-45AE-878A-BAB7291924A1}", "core-properties"), ("{6668398D-A668-4E3E-A5EB-62B293D839F1}", "extended-properties") })
        {
            if (package.FirstRelationship("/", type)?.Target is { } part && package.Exists(part))
                items.TryAdd(id, (part, load(part)));
        }
        // Word supplies the cover page properties where the package has none, their values empty (docx/external/
        // libreoffice/extras-ooxmlexport/sdt-header: a date control bound to PublishDate in a header's cell shows
        // nothing, not its stored "February 28, 2013"; dkvert, wpg-nested: controls showing their placeholder keep it).
        XNamespace cover = "http://schemas.microsoft.com/office/2006/coverPageProps";
        items.TryAdd("{55AF091B-3C7A-41E3-B477-F2FDAA23CFDA}", (null, new XDocument(new XElement(cover + "CoverPageProperties",
            new[] { "PublishDate", "Abstract", "CompanyAddress", "CompanyPhone", "CompanyFax", "CompanyEmail" }.Select(n => new XElement(cover + n))))));
        return items;
    }
}
