using System.Globalization;
using System.Text;
using System.Xml.Linq;

namespace FreeSlate.Xlsx.Styles;

// The differential formats sorts and filters add: a sort by a color and a filter by a color name theirs by number.
public sealed partial class Stylesheet
{
    readonly List<string> addedDifferentialFormats = [];

    /// <summary>
    /// The number of a differential format given as its element's content (what stands inside dxf, without a prefix),
    /// added at the end of the workbook's list where none added before is the same.
    /// </summary>
    internal int AddDifferentialFormat(string content)
    {
        var at = addedDifferentialFormats.IndexOf(content);
        if (at >= 0)
            return differentialFormats.Count - addedDifferentialFormats.Count + at;
        var element = XElement.Parse($"<dxf xmlns=\"{Main}\">{content}</dxf>");
        differentialFormats.Add(ReadDifferential(element));
        addedDifferentialFormats.Add(content);
        return differentialFormats.Count - 1;
    }

    /// <summary>The differential formats added, as the list of the styles part writes them with its prefix.</summary>
    string AddedDifferentialFormats(string prefix)
    {
        var items = new StringBuilder();
        foreach (var content in addedDifferentialFormats)
        {
            // The content's elements take the part's prefix: in a part without one the main namespace is in force.
            var inner = prefix.Length == 0 ? content : Prefixed(content, prefix);
            items.Append('<').Append(prefix).Append("dxf>").Append(inner).Append("</").Append(prefix).Append("dxf>");
        }
        return items.ToString();

        static string Prefixed(string content, string prefix)
        {
            var element = XElement.Parse($"<dxf xmlns=\"{Main}\">{content}</dxf>");
            var text = new StringBuilder();
            foreach (var child in element.Elements())
                Write(child, prefix, text);
            return text.ToString();
        }

        static void Write(XElement element, string prefix, StringBuilder text)
        {
            text.Append('<').Append(prefix).Append(element.Name.LocalName);
            foreach (var attribute in element.Attributes().Where(a => !a.IsNamespaceDeclaration))
                text.Append(' ').Append(attribute.Name.LocalName).Append("=\"").Append(XmlOut.Escape(attribute.Value, attribute: true)).Append('"');
            if (!element.HasElements)
            {
                text.Append("/>");
                return;
            }
            text.Append('>');
            foreach (var child in element.Elements())
                Write(child, prefix, text);
            text.Append("</").Append(prefix).Append(element.Name.LocalName).Append('>');
        }
    }

    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// <summary>A color as differential formats write it: alpha, red, green and blue in hexadecimal.</summary>
    internal static string Argb(uint rgb) => "FF" + (rgb & 0xFFFFFF).ToString("X6", CultureInfo.InvariantCulture);
}
