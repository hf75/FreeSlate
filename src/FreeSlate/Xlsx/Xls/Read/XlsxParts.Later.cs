using System.Text;
using System.Xml.Linq;
using FreeSlate.Xlsx.IO;

namespace FreeSlate.Xlsx.Xls;

// What the reading of later records takes from the making of the package.
sealed partial class XlsxParts
{
    internal FormulaDecoder Formulas => decoder;

    /// <summary>The elements of a page's settings (options, margins, setup, headers, breaks), as a sheet has them.</summary>
    internal IEnumerable<XElement> Printing(XlsSheet page, int index)
    {
        var markup = new XmlOut();
        markup.Raw("<page xmlns=\"" + Main + "\">");
        new XlsxSheet(this, page, index, "").Page(markup);
        markup.Raw("</page>");
        return XElement.Parse(Encoding.UTF8.GetString(markup.ToArray())).Elements().ToList();
    }

    sealed partial class XlsxSheet
    {
        public void Page(XmlOut markup) => Printing(markup);
    }
}
