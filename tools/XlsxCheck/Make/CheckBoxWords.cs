using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Make;

/// <summary>
/// Words for check boxes in cells and what happens to the cells that have them (script 29): <c>boxes B2:B5</c> makes them,
/// <c>rows-insert 3 2</c>, <c>rows-delete 3 2</c>, <c>columns-insert C 1</c>, <c>columns-delete C 1</c> insert and delete lines,
/// <c>cells-copy A1:A3 C1 [what=formats]</c>, <c>cells-move A1 C1</c>, <c>cells-fill A1:A2 A1:A9</c>, <c>cells-down A1:A9</c>,
/// <c>cells-clear A1:A9 [what=contents]</c>, <c>list-make A1:C4</c>, <c>list-row [2]</c>, <c>list-column [2]</c> a table and what is added to it.
/// The facts of a workbook with check boxes tell each cell that has one and what it holds.
/// </summary>
public sealed class CheckBoxWords : MakeWords
{
    static int Number(string text) => int.Parse(text, CultureInfo.InvariantCulture);

    static int Count(MakeLine line) => line.Words.Count > 1 ? Number(line[1]) : 1;

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "boxes":
                sheet.AddCheckBoxes(line[0]);
                return true;
            case "rows-insert":
                sheet.InsertRows(Number(line[0]) - 1, Count(line));
                return true;
            case "rows-delete":
                sheet.DeleteRows(Number(line[0]) - 1, Count(line));
                return true;
            case "columns-insert":
                sheet.InsertColumns(CellRef.Parse(line[0] + "1").Column, Count(line));
                return true;
            case "columns-delete":
                sheet.DeleteColumns(CellRef.Parse(line[0] + "1").Column, Count(line));
                return true;
            case "cells-copy":
                sheet.CopyCells(line[0], line[1]);
                return true;
            case "cells-move":
                sheet.MoveCells(line[0], line[1]);
                return true;
            case "cells-fill":
                sheet.Fill(line[0], line[1]);
                return true;
            case "cells-down":
                sheet.FillDown(line[0]);
                return true;
            case "cells-clear":
                sheet.ClearCells(line[0], line.Get("what") switch { "contents" => CellClear.Contents, "formats" => CellClear.Formats, _ => CellClear.All });
                return true;
            case "list-make":
                sheet.AddTable(line[0]);
                return true;
            case "list-row":
                sheet.Tables.First().AddRow(line.Words.Count > 0 ? Number(line[0]) - 1 : null);
                return true;
            case "list-column":
                sheet.Tables.First().AddColumn(line.Words.Count > 0 ? Number(line[0]) - 1 : null);
                return true;
            default:
                return false;
        }
    }

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "boxes":
                sheet.Range[line[0]].CellControl.SetCheckbox();
                return true;
            case "rows-insert":
                sheet.Range[$"{line[0]}:{Number(line[0]) + Count(line) - 1}"].Insert();
                return true;
            case "rows-delete":
                sheet.Range[$"{line[0]}:{Number(line[0]) + Count(line) - 1}"].Delete();
                return true;
            case "columns-insert":
                sheet.Range[Columns(line)].Insert();
                return true;
            case "columns-delete":
                sheet.Range[Columns(line)].Delete();
                return true;
            case "cells-copy":
                sheet.Range[line[0]].Copy(sheet.Range[line[1]]);
                return true;
            case "cells-move":
                sheet.Range[line[0]].Cut(sheet.Range[line[1]]);
                return true;
            case "cells-fill":
                sheet.Range[line[0]].AutoFill(sheet.Range[line[1]], 0);
                return true;
            case "cells-down":
                sheet.Range[line[0]].FillDown();
                return true;
            case "cells-clear":
                _ = line.Get("what") switch { "contents" => sheet.Range[line[0]].ClearContents(), "formats" => sheet.Range[line[0]].ClearFormats(), _ => sheet.Range[line[0]].Clear() };
                return true;
            case "list-make":
                sheet.ListObjects.Add(1, sheet.Range[line[0]], Type.Missing, 1);
                return true;
            case "list-row":
                sheet.ListObjects[1].ListRows.Add(line.Words.Count > 0 ? Number(line[0]) : Type.Missing);
                return true;
            case "list-column":
                sheet.ListObjects[1].ListColumns.Add(line.Words.Count > 0 ? Number(line[0]) : Type.Missing);
                return true;
            default:
                return false;
        }

        static string Columns(MakeLine line) => $"{line[0]}:{CellRef.ColumnName(CellRef.Parse(line[0] + "1").Column + Count(line) - 1)}";
    }

    public override IEnumerable<string> Facts(ZipArchive file)
    {
        if (MakeFacts.Xml(file, "xl/styles.xml") is not { } styles)
            yield break;
        var boxed = Children(styles, "cellXfs").SelectMany(e => e.Elements()).Select(xf => xf.Descendants().Any(e => e.Name.LocalName == "xfComplement")).ToList();
        if (!boxed.Contains(true))
            yield break;
        bool Is(XAttribute? style) => style != null && Number(style.Value) is var index && index < boxed.Count && boxed[index];
        // The bags of DXFComplements are for the format Excel keeps with a table's column beside its cells; the engine keeps none.
        foreach (var bag in MakeFacts.Xml(file, "xl/featurePropertyBag/featurePropertyBag.xml")?.Elements() ?? [])
        {
            if ((string?)bag.Attribute("type") != "DXFComplements")
                yield return "bag " + (string?)bag.Attribute("type");
        }
        var texts = MakeFacts.Xml(file, "xl/sharedStrings.xml")?.Elements().Select(e => string.Concat(e.Descendants().Where(t => t.Name.LocalName == "t").Select(t => t.Value))).ToList() ?? [];
        foreach (var (name, sheet) in MakeFacts.Sheets(file))
        {
            foreach (var columns in Children(sheet, "cols").SelectMany(e => e.Elements()).Where(c => Is(c.Attribute("style"))))
                yield return $"{name}: boxes in the columns {(string?)columns.Attribute("min")} to {(string?)columns.Attribute("max")}";
            foreach (var row in Children(sheet, "sheetData").SelectMany(e => e.Elements()))
            {
                if ((string?)row.Attribute("customFormat") == "1" && Is(row.Attribute("s")))
                    yield return $"{name}: boxes in row {(string?)row.Attribute("r")}";
                foreach (var cell in row.Elements().Where(c => Is(c.Attribute("s"))))
                {
                    var value = Children(cell, "v").FirstOrDefault()?.Value;
                    yield return $"{name}: box {(string?)cell.Attribute("r")} {((string?)cell.Attribute("t"), value) switch
                    {
                        (_, null) => "empty",
                        ("b", "1") => "TRUE",
                        ("b", _) => "FALSE",
                        ("s", { } index) => "'" + texts[Number(index)] + "'",
                        var (_, held) => held,
                    }}{(Children(cell, "f").Any() ? " of a formula" : "")}";
                }
            }
        }
        static IEnumerable<XElement> Children(XElement element, string name) => element.Elements().Where(e => e.Name.LocalName == name);
    }
}
