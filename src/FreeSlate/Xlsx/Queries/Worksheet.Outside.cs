using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.IO;
using FreeSlate.Xlsx.Queries;

namespace FreeSlate.Xlsx;

// What fills the sheet from outside the workbook.
public sealed partial class Worksheet
{
    static readonly XNamespace Relating = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>
    /// The places of the sheet that are filled from outside: tables (<see cref="Table.QueryTable"/>) and plain ranges, which
    /// Excel made before there were tables and makes still of text files and pages.
    /// </summary>
    public IReadOnlyList<QueryTable> QueryTables => [.. Workbook.QueryTableParts.All.Where(q => ReferenceEquals(q.Sheet, this))];

    /// <summary>Makes a column as wide as something in it needs, or as wide as the sheet's others where that is more than they are.</summary>
    internal void FitColumn(int column, int pixels)
    {
        // Excel counts the margin of a cell twice here (measured: 85 pixels where the others have 80).
        var most = DefaultPixels() + 5;
        if (pixels > most && OwnPixels(column) == DefaultPixels())
            return;
        ChangeColumns(column, column, look => look with { Width = FileWidth(Math.Min(pixels, most)), Custom = true, BestFit = pixels <= most, Hidden = false });
    }

    /// <summary>Gives cells links to addresses outside the workbook, all at once.</summary>
    internal void PutLinks(IReadOnlyList<(int Row, int Column, string Target)> links)
    {
        if (links.Count == 0 || Part == null)
            return;
        var package = Workbook.Package;
        var part = OpcPackage.RelationshipsPart(Part);
        var document = package.Exists(part) ? new XDocument(package.ReadXml(part)) : new XDocument(new XElement(Relating + "Relationships"));
        var ids = document.Root!.Elements().Select(e => (string?)e.Attribute("Id")).ToHashSet();
        var number = ids.Count;
        var (section, element) = RangeEditor.Section(this, "hyperlinks");
        foreach (var (row, column, target) in links)
        {
            string id;
            do
                id = "rId" + (++number).ToString(CultureInfo.InvariantCulture);
            while (ids.Contains(id));
            document.Root.Add(new XElement(Relating + "Relationship", new XAttribute("Id", id), new XAttribute("Type", RangeEditor.HyperlinkType), new XAttribute("Target", target), new XAttribute("TargetMode", "External")));
            element.Add(new XElement(element.Name.Namespace + "hyperlink", new XAttribute("ref", new CellRef(row, column).ToString()), new XAttribute(XName.Get("id", RangeEditor.RelationshipsNamespace), id),
                this[row, column] is { Kind: ValueKind.Text } value && value.Text == target ? null : new XAttribute("display", target)));
            SetNamedStyle(new RangeRef(row, column, row, column), "Hyperlink");
        }
        package.Replace(part, PackageParts.Bytes(document));
        RangeEditor.Write(this, section, element, "hyperlink");
        Touch();
    }
}
