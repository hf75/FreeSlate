using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Make;

// Named sheet views: sheet-view "Name" adds one, sheet-view-copy "Name" as="Other", sheet-view-rename "Name" "Other" and
// sheet-view-delete "Name" change it. An Excel enters none of a workbook that lies on a disk, so what they filter is in the
// workbook the blocks begin with (views/views.xlsx). filter-off A1 takes the arrows of a table, filter-on A1 puts them back,
// unlist A1 makes a table a range, resize-table A1 A1:D10 gives it other cells.
public sealed partial class ToolWords
{
    static bool NamedViews(Worksheet sheet, MakeLine line)
    {
        NamedSheetView Named() => sheet.NamedSheetViews[line[0]] ?? throw new InvalidOperationException($"There is no view {line[0]}.");
        Table Of() => sheet.Workbook.Tables.First(t => t.Sheet == sheet && t.Range.Contains(CellRef.Parse(line[0])));
        switch (line.Op)
        {
            case "sheet-view":
                sheet.NamedSheetViews.Add(line[0]);
                return true;
            case "sheet-view-copy":
                Named().Duplicate(line.Get("as"));
                return true;
            case "sheet-view-rename":
                Named().Name = line[1];
                return true;
            case "sheet-view-delete":
                Named().Delete();
                return true;
            case "filter-off":
                Of().RemoveAutoFilter();
                return true;
            case "filter-on":
                Of().AutoFilter();
                return true;
            case "unlist":
                Of().ConvertToRange();
                return true;
            case "resize-table":
                Of().Resize(line[1]);
                return true;
        }
        return false;
    }

    static bool NamedViewsExcel(dynamic sheet, MakeLine line)
    {
        // Excel answers nothing for a view the sheet does not have.
        dynamic Named() => sheet.NamedSheetViews.GetItem(line[0]) ?? throw new COMException($"There is no view {line[0]}.");
        switch (line.Op)
        {
            case "sheet-view":
                sheet.NamedSheetViews.Add(line[0]);
                return true;
            case "sheet-view-copy":
                if (line.Get("as") is { } name)
                    Named().Duplicate(name);
                else
                    Named().Duplicate();
                return true;
            case "sheet-view-rename":
                Named().Name = line[1];
                return true;
            case "sheet-view-delete":
                Named().Delete();
                return true;
            case "filter-off" or "filter-on":
                sheet.Range[line[0]].ListObject.ShowAutoFilter = line.Op == "filter-on";
                return true;
            case "unlist":
                sheet.Range[line[0]].ListObject.Unlist();
                return true;
            case "resize-table":
                sheet.Range[line[0]].ListObject.Resize(sheet.Range[line[1]]);
                return true;
        }
        return false;
    }

    /// <summary>What the files say of the views of each sheet, without the numbers they get by chance.</summary>
    static IEnumerable<string> NamedViewFacts(ZipArchive file, Dictionary<string, string> parts)
    {
        foreach (var (name, part) in parts)
        {
            var folder = part[..part.LastIndexOf('/')];
            foreach (var relationship in Children(Part(file, $"{folder}/_rels/{part[(folder.Length + 1)..]}.rels"), "Relationship").Where(r => ((string)r.Attribute("Type")!).EndsWith("/namedSheetView", StringComparison.Ordinal)))
            {
                foreach (var view in Children(Part(file, ((string)relationship.Attribute("Target")!).Replace("../", "xl/").TrimStart('/')), "namedSheetView"))
                {
                    var called = $"{name}: sheet view \"{Decoded((string?)view.Attribute("name"))}\"{(Guid.TryParse((string?)view.Attribute("id"), out _) ? "" : " without a number")}";
                    yield return called;
                    foreach (var filter in Children(view, "nsvFilter"))
                    {
                        yield return $"{called} filters {(string?)filter.Attribute("ref")} of table {(string?)filter.Attribute("tableId")}";
                        foreach (var rule in filter.Elements().SelectMany(e => e.Name.LocalName == "sortRules" ? e.Elements().Prepend(new XElement("sortRules", e.Attributes())) : [e]))
                        {
                            var plain = new XElement(rule);
                            plain.Attribute("id")?.Remove();
                            yield return $"{called} {(string?)filter.Attribute("ref")}: {MakeFacts.Canonical(plain)}";
                        }
                    }
                }
            }
        }
    }
}
