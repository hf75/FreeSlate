using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate.Xlsx;

// Hyperlinks changed where they are.
public sealed partial class Worksheet
{
    /// <summary>
    /// Lets a hyperlink of the sheet lead elsewhere, or tell another tip. Its cells keep their texts and looks: a link that shows its address goes on showing the old one, as in Excel.
    /// </summary>
    /// <param name="link">One of <see cref="Hyperlinks"/>.</param>
    /// <param name="address">A page, a file, a mail address; null for a place in the workbook.</param>
    /// <param name="location">The place there, or in the workbook.</param>
    /// <param name="tip">The text shown when the pointer rests on it; null for none.</param>
    /// <returns>The link as it stands now.</returns>
    /// <exception cref="InvalidOperationException">The sheet does not have the link any more.</exception>
    public Hyperlink ChangeHyperlink(Hyperlink link, string? address, string? location, string? tip)
    {
        ArgumentNullException.ThrowIfNull(link);
        Formattable("insertHyperlinks");
        Refusals.Unshared(Workbook);
        foreach (var section in Sections.Where(s => s.Name == "hyperlinks" && s.Markup != null).ToList())
        {
            if (SheetMarkup.Parse(section.Markup!) is not { } element
                || element.Elements().FirstOrDefault(e => e.Name.LocalName == "hyperlink" && RangeRef.TryParse((string?)e.Attribute("ref"), out var cells) && cells == link.Range) is not { } found)
            {
                continue;
            }
            address = string.IsNullOrEmpty(address) ? null : Whole(address);
            CheckLink(address, location, null, tip);
            var changed = link with { Address = address, Location = string.IsNullOrEmpty(location) ? null : location, Tip = string.IsNullOrEmpty(tip) ? null : tip };
            if (address != link.Address)
            {
                found.SetAttributeValue(XName.Get("id", RangeEditor.RelationshipsNamespace),
                    address == null ? null : RangeEditor.AddRelationship(Workbook.Package, Part!, RangeEditor.HyperlinkType, address.Replace(" ", "%20", StringComparison.Ordinal), true));
            }
            found.SetAttributeValue("location", changed.Location);
            found.SetAttributeValue("tooltip", changed.Tip);
            RangeEditor.Write(this, section, element, "hyperlink");
            DropLinkTargets();
            Touch();
            return changed;
        }
        throw new InvalidOperationException("The sheet does not have this hyperlink any more.");
    }
}
