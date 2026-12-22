using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// Sparklines in copies, moves and clears of ranges, as Excel 16 has them (measured): the sparklines of cells copied
/// are copied with them and read data as far from them as before, on the sheet the copy goes to where they read their
/// own sheet (B1's, of Accent!C1:G1, copied to A8 of the sheet Accent Darker 25% reads 'Accent Darker 25%'!C8:G8);
/// the sparklines of cells copied over go, as do those of cells cleared of all (F4's, once E3:F4 is cleared), not those
/// of cells cleared of their contents. Sparklines moved to another sheet go there and read the cells they read before.
/// A sparkline put somewhere joins a group of the same look on that sheet, or one made like its own.
/// </summary>
static partial class RangeSparklines
{
    const string Extension = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
    const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    static readonly XNamespace X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    static readonly XNamespace Xm = "http://schemas.microsoft.com/office/excel/2006/main";

    /// <summary>A sparkline taken from its cell: the look of its group, itself, the cell and the data it reads.</summary>
    internal sealed record Taken(XElement Look, XElement Sparkline, CellRef Cell, string? Data);

    /// <summary>The sparklines of the cells of a range, taken before anything changes.</summary>
    internal static List<Taken> Of(Worksheet sheet, RangeRef range)
    {
        var list = new List<Taken>();
        if (Find(sheet) is not { } found)
            return list;
        foreach (var group in Children(found.Groups, "sparklineGroup"))
        {
            XElement? look = null;
            foreach (var sparkline in group.Descendants().Where(e => e.Name.LocalName == "sparkline"))
            {
                if (Cell(sparkline) is not { } cell || !range.Contains(cell.Row, cell.Column))
                    continue;
                look ??= Look(group);
                list.Add(new Taken(look, new XElement(sparkline), cell, Children(sparkline, "f").FirstOrDefault()?.Value));
            }
        }
        return list;
    }

    /// <summary>Takes away the sparklines of the cells of a range; tells whether there were any.</summary>
    internal static bool Remove(Worksheet sheet, RangeRef range)
    {
        if (Find(sheet) is not { } found)
            return false;
        var gone = found.Groups.Descendants().Where(e => e.Name.LocalName == "sparkline" && Cell(e) is { } cell && range.Contains(cell.Row, cell.Column)).ToList();
        if (gone.Count == 0)
            return false;
        gone.ForEach(e => e.Remove());
        Write(sheet, found);
        return true;
    }

    /// <summary>Puts copies of sparklines at the cells their cells are copied to, reading data as far from them as before.</summary>
    internal static void Copy(Worksheet source, Worksheet target, List<Taken> taken, int down, int right) =>
        Put(target, taken, down, right, line =>
        {
            var to = new CellRef(line.Cell.Row + down, line.Cell.Column + right);
            if (string.IsNullOrEmpty(line.Data) || FormulaParser.TryParse(line.Data, line.Cell.Row, line.Cell.Column) is not { } parsed)
                return line.Data;
            var moved = new Relocation().At(parsed, line.Cell.Row, line.Cell.Column, to.Row, to.Column) ?? parsed;
            if (!ReferenceEquals(source, target))
                moved = new Requalified(source.Name, new SheetPrefix(Culture.EnUS.SheetName(target.Name), null, target.Name, null)).Rewrite(moved);
            return FormulaWriter.Write(moved, to.Row, to.Column);
        });

    /// <summary>Puts sparklines moved to another sheet at their cells' new places, reading what they read before.</summary>
    internal static void Move(Worksheet source, Worksheet target, List<Taken> taken, int down, int right, ReferenceRewriter rewriter) =>
        Put(target, taken, down, right, line =>
            !string.IsNullOrEmpty(line.Data) && FormulaParser.TryParse(line.Data, 0, 0) is { } parsed && rewriter.Fixed(parsed, source) is { } rewritten
                ? FormulaWriter.Write(rewritten, 0, 0) : line.Data);

    static void Put(Worksheet target, List<Taken> taken, int down, int right, Func<Taken, string?> data)
    {
        if (taken.Count == 0)
            return;
        var found = Find(target) ?? Make(target);
        foreach (var line in taken)
        {
            var signature = Signature(line.Look);
            var group = Children(found.Groups, "sparklineGroup").FirstOrDefault(g => Signature(Look(g)) == signature);
            if (group == null)
            {
                group = new XElement(line.Look);
                group.Add(new XElement(X14 + "sparklines"));
                found.Groups.Add(group);
            }
            var sparklines = Children(group, "sparklines").FirstOrDefault();
            if (sparklines == null)
                group.Add(sparklines = new XElement(X14 + "sparklines"));
            var sparkline = new XElement(line.Sparkline);
            var cell = new CellRef(line.Cell.Row + down, line.Cell.Column + right);
            if (Children(sparkline, "sqref").FirstOrDefault() is { } place)
                place.Value = cell.ToString();
            if (data(line) is { } text && Children(sparkline, "f").FirstOrDefault() is { } formula)
                formula.Value = text;
            sparklines.Add(sparkline);
        }
        Write(target, found);
    }

    /// <summary>The sheet's extensions with the list of its sparkline groups, where it has one.</summary>
    sealed record Found(SheetSection Section, XElement List, XElement Groups);

    static Found? Find(Worksheet sheet)
    {
        foreach (var section in sheet.Sections)
        {
            if (section.Name != "extLst" || section.Markup == null || SheetMarkup.Parse(section.Markup) is not { } list)
                continue;
            var groups = Children(list, "ext").Where(e => (string?)e.Attribute("uri") == Extension)
                .SelectMany(e => Children(e, "sparklineGroups")).FirstOrDefault();
            if (groups != null)
                return new Found(section, list, groups);
        }
        return null;
    }

    /// <summary>The list of sparkline groups made on a sheet that has none: in its extensions, made where it has none either.</summary>
    static Found Make(Worksheet sheet)
    {
        var groups = new XElement(X14 + "sparklineGroups", new XAttribute(XNamespace.Xmlns + "xm", Xm.NamespaceName));
        if (sheet.Sections.Find(s => s.Name == "extLst" && s.Markup != null) is { } section && SheetMarkup.Parse(section.Markup!) is { } list)
        {
            list.Add(Extended(list.Name.Namespace, groups));
            return new Found(section, list, groups);
        }
        var main = XNamespace.Get(sheet.MainNamespace.Length > 0 ? sheet.MainNamespace : Main);
        list = new XElement(main + "extLst", Extended(main, groups));
        return new Found(RangeEditor.Insert(sheet, "extLst", list.ToString(SaveOptions.DisableFormatting)), list, groups);

        static XElement Extended(XNamespace main, XElement groups) =>
            new(main + "ext", new XAttribute(XNamespace.Xmlns + "x14", X14.NamespaceName), new XAttribute("uri", Extension), groups);
    }

    /// <summary>Writes the extensions back: groups left without sparklines go, and so do the list and the extensions where empty.</summary>
    static void Write(Worksheet sheet, Found found)
    {
        foreach (var group in Children(found.Groups, "sparklineGroup").ToList())
        {
            if (!group.Descendants().Any(e => e.Name.LocalName == "sparkline"))
                group.Remove();
        }
        if (!found.Groups.Elements().Any())
            found.Groups.Parent?.Remove();
        if (!found.List.Elements().Any())
            sheet.Sections.Remove(found.Section);
        else
            found.Section.Markup = found.List.ToString(SaveOptions.DisableFormatting);
        sheet.MarkupChanged();
    }

    static CellRef? Cell(XElement sparkline) =>
        Children(sparkline, "sqref").FirstOrDefault() is { } place && RangeRef.TryParse(place.Value.Trim(), out var range) ? range.First : null;

    /// <summary>A group as it looks: itself without its sparklines and its id.</summary>
    static XElement Look(XElement group)
    {
        var look = new XElement(group);
        Children(look, "sparklines").ToList().ForEach(e => e.Remove());
        look.Attributes().Where(a => a.Name.LocalName == "uid").Remove();
        return look;
    }

    /// <summary>What tells looks apart: the markup without the namespaces' declarations.</summary>
    static string Signature(XElement look)
    {
        var copy = new XElement(look);
        copy.DescendantsAndSelf().Attributes().Where(a => a.IsNamespaceDeclaration).Remove();
        return copy.ToString(SaveOptions.DisableFormatting);
    }

    static IEnumerable<XElement> Children(XElement element, string local) => element.Elements().Where(e => e.Name.LocalName == local);

    /// <summary>References to one sheet made references to another.</summary>
    sealed class Requalified(string sheet, SheetPrefix prefix) : NodeRewriter
    {
        public ParsedFormula Rewrite(ParsedFormula formula)
        {
            var root = Visit(formula.Root);
            return ReferenceEquals(root, formula.Root) ? formula : new ParsedFormula(root, formula.Trailing);
        }

        protected override Node Reference(RefNode node) =>
            node.Sheet is { Book: null, Last: null, First: { } first } && string.Equals(first, sheet, StringComparison.OrdinalIgnoreCase)
                ? new RefNode
                {
                    Sheet = prefix, Kind = node.Kind, Space = node.Space,
                    Row1 = node.Row1, Column1 = node.Column1, Row2 = node.Row2, Column2 = node.Column2,
                    RowAbsolute1 = node.RowAbsolute1, ColumnAbsolute1 = node.ColumnAbsolute1, RowAbsolute2 = node.RowAbsolute2, ColumnAbsolute2 = node.ColumnAbsolute2,
                }
                : node;
    }
}
