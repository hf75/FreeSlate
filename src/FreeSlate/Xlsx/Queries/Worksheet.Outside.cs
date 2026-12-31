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

    /// <summary>The most characters a column is wide that is fitted to what a refresh puts into it.</summary>
    const int FilledCharacters = 80;

    /// <summary>Makes the columns of a range as wide as its cells need that a refresh has written, within <see cref="FitFilled(int, int)"/>'s limit.</summary>
    internal void FitFilled(RangeRef range)
    {
        Load();
        var needed = new Fitting(this, Zoom).Columns(range.Column, range.LastColumn, range.Row, range.LastRow);
        for (var i = 0; i < needed.Length; i++)
        {
            if (needed[i] > 0)
                FitFilled(range.Column + i, needed[i]);
        }
    }

    /// <summary>
    /// Makes a column as wide as what a refresh has written into it needs, 80 characters at most (measured: 568 pixels where a
    /// digit has 7, 808 where it has 10). Excel also stops at two thirds of its window, of which nothing is known here. A
    /// column that is as wide already stays as it is: one that was put in, which is as wide as the one before it, is not
    /// marked as fitted then (measured).
    /// </summary>
    internal void FitFilled(int column, int pixels)
    {
        var width = FileWidth(Math.Min(pixels, FilledCharacters * Digit + 8));
        ChangeColumns(column, column, look => look.Custom && !look.Hidden && look.Width == width ? look : look with { Width = width, Custom = true, BestFit = true, Hidden = false });
    }

    /// <summary>
    /// Makes the columns under a cell of a page that is merged with others as wide as its text needs, each wider by as much as
    /// it is wide already (measured with texts, numbers and columns of many widths). No column gets wider than 320 pixels for it,
    /// one that is wider stays as it is, and all of them together get no wider than what is left of that for each of them, their
    /// own widths taken off: a long text over two columns of 14 and 15 pixels has 611, and wraps.
    /// </summary>
    internal void WidenMerged(RangeRef cells, int needed)
    {
        const int Widest = 320;
        var widths = Enumerable.Range(cells.Column, cells.Columns).Select(c => (long)OwnPixels(c)).ToArray();
        var sum = widths.Sum();
        if (needed <= sum)
            return;
        var made = Math.Max(Math.Min(needed, widths.Length * Widest - sum), sum);
        for (var i = 0; i < widths.Length; i++)
        {
            if (widths[i] > Widest)
                continue;
            var width = FileWidth((int)Math.Min(widths[i] * made / sum, Widest));
            ChangeColumns(cells.Column + i, cells.Column + i, look => look with { Width = width, Custom = true, BestFit = false, Hidden = false });
        }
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
            document.Root.Add(new XElement(Relating + "Relationship", new XAttribute("Id", id), new XAttribute("Type", RangeEditor.HyperlinkType), new XAttribute("Target", Openable.Address(target)), new XAttribute("TargetMode", "External")));
            element.Add(new XElement(element.Name.Namespace + "hyperlink", new XAttribute("ref", new CellRef(row, column).ToString()), new XAttribute(XName.Get("id", RangeEditor.RelationshipsNamespace), id),
                this[row, column] is { Kind: ValueKind.Text } value && value.Text == target || target.Length > Openable.LongestPlace ? null : new XAttribute("display", target)));
            SetNamedStyle(new RangeRef(row, column, row, column), "Hyperlink");
        }
        package.Replace(part, PackageParts.Bytes(document));
        RangeEditor.Write(this, section, element, "hyperlink");
        Touch();
    }
}
