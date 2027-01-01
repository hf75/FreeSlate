using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx;

namespace FreeSlate.Docx;

/// <summary>
/// The content controls of a document whose text is another one than that of the data they are bound to (see <see cref="DataBinding"/>).
/// Word puts the text of the data in its place when it opens the document, and calls a signature broken then: the data are not signed, and
/// whoever changes them changes what is read. Measured in Word 365 with signed documents of one control each: texts, dates, lists, in the
/// body and in a header; a check box shows the state its data say, and the signature holds. A control that says it shows its placeholder
/// is filled as soon as its data say anything, also the same. A control of formatted text is read again unless the sum over its data
/// beside its binding is right, whatever it says. And one that does not say which data it is bound to, where several have what it names,
/// shows now these, now those.
/// </summary>
static class BoundTexts
{
    static readonly string[] Stories = ["header", "footer", "footnotes", "endnotes", "comments"];

    /// <summary>The first part with such a control; null where all say what their data say.</summary>
    public static string? Stale(OpcPackage package) => All(package, unsure: false).Select(s => s.Part).FirstOrDefault();

    /// <summary>What a document is saved with so that its controls say what their data say, and which, as Word would have saved it; null where they do.</summary>
    public static Dictionary<string, byte[]?>? Settled(OpcPackage package)
    {
        Dictionary<string, byte[]?>? parts = null;
        foreach (var (part, controls) in All(package, unsure: true))
        {
            using var stream = new MemoryStream(package.ReadBytes(part), false);
            var document = BoundedXml.Load(stream, LoadOptions.PreserveWhitespace);
            var all = document.Descendants().Where(e => e.Name.LocalName == "sdt").ToList();
            foreach (var (place, text, value, sum, item) in controls)
            {
                if (text != null)
                    Put(all[place], text, value);
                if (sum != null)
                    Sum(document.Root!, all[place], sum);
                var (w, properties) = (all[place].Name.Namespace, all[place].Element(all[place].Name.Namespace + "sdtPr"));
                if (item != null && properties != null)
                    (properties.Element(w + "dataBinding") ?? DataBinding.Formatted(properties))?.SetAttributeValue(w + "storeItemID", item);
            }
            (parts ??= new Dictionary<string, byte[]?>(StringComparer.OrdinalIgnoreCase))[part] = PackageParts.Bytes(document);
        }
        return parts;
    }

    /// <summary>
    /// The parts with such controls, and of each control its place among all of the part, the text of its data (null: it stays as it is),
    /// what these say and the sum over them, and, if asked for, the id of the data where it is not sure which they are.
    /// </summary>
    static IEnumerable<(string Part, List<(int Place, string? Text, string Value, string? Sum, string? Item)> Controls)> All(OpcPackage package, bool unsure)
    {
        if (package.FirstRelationship("/", "officeDocument") is not { External: false, Target: var main } || !package.Exists(main) || !package.ContentType(main).Contains("word", StringComparison.OrdinalIgnoreCase))
            yield break;
        DataBinding? data = null;
        foreach (var part in package.Relationships(main).Where(r => !r.External && Array.Exists(Stories, r.Is)).Select(r => r.Target).Prepend(main).Distinct(StringComparer.OrdinalIgnoreCase))
        {
            if (!package.Exists(part) || package.ReadBytes(part).AsSpan().IndexOf("dataBinding"u8) < 0)
                continue;
            var controls = new List<(int, string?, string, string?, string?)>();
            var unending = false;
            try
            {
                var place = -1;
                foreach (var control in package.ReadXml(part).Descendants().Where(e => e.Name.LocalName == "sdt"))
                {
                    place++;
                    var fresh = Fresh(control, data ??= new DataBinding(package, main, name => package.ReadXml(name)));
                    var item = unsure && control.Child("sdtPr") is { } properties ? data.Unsure(properties) : null;
                    if (fresh != null || item != null)
                        controls.Add((place, fresh?.Text, fresh?.Value ?? "", fresh?.Sum, item));
                }
                // What the rest of them show nobody can say.
                unending = data?.IsSpent == true;
            }
            catch (XmlException)
            {
                // Data that are no XML: nothing is bound to them.
            }
            if (controls.Count > 0 || unending)
                yield return (part, controls);
        }
    }

    /// <summary>The text Word puts into a control when it opens the document, and the value it has from the data; null where it leaves it as it is.</summary>
    static (string? Text, string Value, string? Sum)? Fresh(XElement control, DataBinding data)
    {
        if (control.Child("sdtPr") is not { } properties || control.Child("sdtContent") is not { } content || properties.Elements().Any(e => e.Name.LocalName == "checkbox")
            || data.Value(properties) is not { } value)
            return null;
        var placeholder = properties.ShowsPlaceholder();
        // Formatted text the data hold as a document of their own stays as it is stored: with the right sum Word shows that.
        if (value.Length > 0 && DataBinding.IsFormatted(properties))
            return data.IsCurrent(properties) && !placeholder ? null : (data.Text(properties) is { } other && (placeholder || other != Said(content)) ? other : null, value, data.SumOf(properties));
        if (data.Text(properties) is not { } text)
            return null;
        // Without data it is made to show its placeholder, whatever it says.
        if (value.Length > 0 && !placeholder && (Said(content) == text || SameDay(properties.Child("date"), value)))
            return null;
        return (text, value, null);
    }

    /// <summary>
    /// Whether a date control knows the day its data say, and only writes it otherwise: the names of days and months are not everywhere
    /// those of Word, which then has them right.
    /// </summary>
    static bool SameDay(XElement? date, string value) =>
        date?.Child("dateFormat").Val() is { } format && format.Any(c => c is 'M' or 'd' or 't' or 'g') && (format.Contains("MMM", StringComparison.Ordinal) || format.Contains("ddd", StringComparison.Ordinal) || format.Contains('t') || format.Contains('g'))
        && Day(date.Attr("fullDate")) is { } known && known == Day(value);

    static DateTime? Day(string? text) =>
        DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out var day) ? day.Date : null;

    /// <summary>The text of a control as the file has it.</summary>
    static string Said(XElement content)
    {
        var text = new StringBuilder();
        Add(content);
        return text.ToString();

        // What was deleted or moved away is not there any more.
        void Add(XElement parent)
        {
            foreach (var e in parent.Elements().Where(e => e.Name.LocalName is not ("del" or "moveFrom")))
            {
                switch (e.Name.Namespace == Wml.W ? e.Name.LocalName : "")
                {
                    case "t":
                        text.Append(e.Value);
                        break;
                    case "tab" when parent.Name.LocalName == "r":
                        text.Append('\t');
                        break;
                    case "br" or "cr":
                        text.Append('\n');
                        break;
                    case "p" when text.Length > 0:
                        text.Append('\n');
                        break;
                }
                Add(e);
            }
        }
    }

    /// <summary>Puts the text of its data into a control, as Word does it: in one run, with the format of the first it had.</summary>
    static void Put(XElement control, string text, string value)
    {
        var w = control.Name.Namespace;
        var (properties, content) = (control.Element(w + "sdtPr")!, control.Element(w + "sdtContent")!);
        var paragraphs = content.Descendants(w + "p").ToList();
        var home = paragraphs.FirstOrDefault() ?? content;
        var format = home.Descendants(w + "r").FirstOrDefault()?.Element(w + "rPr");
        var shown = properties.Element(w + "showingPlcHdr");
        var placeholder = shown != null && (string?)shown.Attribute(w + "val") is not ("0" or "false" or "off");
        if (!placeholder)
            shown?.Remove();
        if (value.Length == 0 && !placeholder)
            Mark(properties, new XElement(w + "showingPlcHdr"));
        else if (value.Length > 0 && placeholder)
        {
            // What it showed until now was a placeholder, in the format of one.
            shown!.Remove();
            format = properties.Element(w + "rPr");
        }
        if (properties.Element(w + "date") is { } date && Day(value) is { } day)
            date.SetAttributeValue(w + "fullDate", day.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture));
        if ((properties.Element(w + "dropDownList") ?? properties.Element(w + "comboBox")) is { } list && list.Attribute(w + "lastValue") != null)
            list.SetAttributeValue(w + "lastValue", value);

        var run = new XElement(w + "r", format == null ? null : new XElement(format));
        var first = true;
        foreach (var line in text.Split('\n'))
        {
            if (!first)
                run.Add(new XElement(w + "br"));
            first = false;
            var piece = true;
            foreach (var words in line.Split('\t'))
            {
                if (!piece)
                    run.Add(new XElement(w + "tab"));
                piece = false;
                if (words.Length > 0)
                    run.Add(new XElement(w + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), words));
            }
        }
        home.Elements().Where(e => e.Name != w + "pPr").ToList().ForEach(e => e.Remove());
        home.Add(run);
        // Paragraphs behind the first go; cells stay.
        foreach (var other in paragraphs.Skip(1).Where(p => p.Parent == content))
            other.Remove();
    }

    /// <summary>Puts the sum over its data beside the binding of a control, in words an older version of Word passes over.</summary>
    static void Sum(XElement root, XElement control, string sum)
    {
        if (DataBinding.Formatted(control.Element(control.Name.Namespace + "sdtPr")!) is not { } binding)
            return;
        const string usual = "w16sdtdh";
        var space = DataBinding.Sum.Namespace;
        if (binding.GetPrefixOfNamespace(space) is not { } prefix)
        {
            prefix = usual;
            for (var k = 1; root.GetNamespaceOfPrefix(prefix) != null; k++)
                prefix = usual + k.ToString(CultureInfo.InvariantCulture);
            root.SetAttributeValue(XNamespace.Xmlns + prefix, space.NamespaceName);
        }
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        var passed = ((string?)root.Attribute(mc + "Ignorable") ?? "").Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        if (!passed.Contains(prefix))
        {
            if (root.GetPrefixOfNamespace(mc) == null)
                root.SetAttributeValue(XNamespace.Xmlns + "mc", mc.NamespaceName);
            root.SetAttributeValue(mc + "Ignorable", string.Join(' ', passed.Append(prefix)));
        }
        binding.SetAttributeValue(DataBinding.Sum, sum);
    }

    /// <summary>Puts a mark among a control's properties, at the place the schema has for it.</summary>
    static void Mark(XElement properties, XElement mark)
    {
        if (properties.Elements().LastOrDefault(e => e.Name.LocalName is "rPr" or "alias" or "tag" or "id" or "lock" or "placeholder" or "temporary") is { } before)
            before.AddAfterSelf(mark);
        else
            properties.AddFirst(mark);
    }
}
