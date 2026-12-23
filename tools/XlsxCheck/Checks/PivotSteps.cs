using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Printing;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Checks;

/// <summary>Steps of `small` for pivot tables: the tables without a sheet, which Excel makes only on a data model, their charts, and what no script asks.</summary>
public sealed class PivotSteps : SmallSteps
{
    public override string Name => "pivot";

    public override void Run(string folder)
    {
        Sheetless(Path.Combine(folder, "sheetless.xlsx"));
        Titles();
        Followed();
    }

    // ---------------------------------------------------------------- without a sheet

    /// <summary>
    /// A chart on the data model as Excel 16 saves one (measured: a table of the columns A, C and N with four values for
    /// each pair of them), made here of the parts it writes: the table with its values, the cache without records, the
    /// workbook's list of both, and the chart that names the table and holds its values.
    /// </summary>
    void Sheetless(string path)
    {
        const string head = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
            main = "xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"", x15 = "xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main\"",
            x14 = "xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"", types = "application/vnd.openxmlformats-officedocument.spreadsheetml.";
        var book = Workbook.Create("Data");
        book.Culture = Culture.DeDE;
        var sheet = book.Sheets[0];
        foreach (var (cell, value) in new (string, CellValue)[] { ("A1", "A"), ("B1", "Cx"), ("C1", "Cy"), ("A2", "Ax"), ("A3", "Ay"), ("A4", "Az"), ("B2", 14), ("B3", 46), ("B4", 78), ("C2", 22), ("C3", 54), ("C4", 86) })
            sheet[cell] = value;
        var chart = sheet.AddChart(ChartKind.Column, "A1:C4", "E2:L16");
        string Values(int value) => $"<x15:c><x15:v>{value}</x15:v></x15:c>";
        var definition = $$"""
            {{head}}<pivotTableDefinition {{main}} name="PivotChartTable1" cacheId="137" dataCaption="Werte" updatedVersion="8" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="8" indent="0" multipleFieldFilters="0" chartFormat="1"><location ref="A1:D6" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"/><pivotFields count="3"><pivotField axis="axisRow" allDrilled="1" showAll="0" dataSourceSort="1" defaultAttributeDrillState="1"><items count="4"><item x="0"/><item x="1"/><item x="2"/><item t="default"/></items></pivotField><pivotField axis="axisCol" allDrilled="1" showAll="0" dataSourceSort="1" defaultAttributeDrillState="1"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><rowItems count="4"><i><x/></i><i><x v="1"/></i><i><x v="2"/></i><i t="grand"><x/></i></rowItems><colFields count="1"><field x="1"/></colFields><colItems count="3"><i><x/></i><i><x v="1"/></i><i t="grand"><x/></i></colItems><dataFields count="1"><dataField name="Summe von N" fld="2" baseField="0" baseItem="0"/></dataFields><extLst><ext uri="{44433962-1CF7-4059-B4EE-95C3D5FFCF73}" {{x15}}><x15:pivotTableData rowCount="4" columnCount="3" cacheId="1777882772">{{string.Concat(new[] { (14, 22), (46, 54), (78, 86), (138, 162) }.Select(r => $"<x15:pivotRow count=\"3\">{Values(r.Item1)}{Values(r.Item2)}{Values(r.Item1 + r.Item2)}</x15:pivotRow>"))}}</x15:pivotTableData></ext></extLst></pivotTableDefinition>
            """;
        var cache = $$"""
            {{head}}<pivotCacheDefinition {{main}} saveData="0" createdVersion="8" refreshedVersion="8" minRefreshableVersion="3" recordCount="0" supportSubquery="1" supportAdvancedDrill="1"><cacheSource type="external" connectionId="1"><extLst><ext uri="{F057638F-6D5F-4e77-A914-E7F072B9BCA8}" {{x14}}><x14:sourceConnection name="ThisWorkbookDataModel"/></ext></extLst></cacheSource><cacheFields count="3"><cacheField name="[Own].[A].[A]" caption="A" numFmtId="0" level="1"><sharedItems count="3"><s v="Ax"/><s v="Ay"/><s v="Az"/></sharedItems></cacheField><cacheField name="[Own].[C].[C]" caption="C" numFmtId="0" hierarchy="2" level="1"><sharedItems count="2"><s v="Cx"/><s v="Cy"/></sharedItems></cacheField><cacheField name="[Measures].[Summe von N]" caption="Summe von N" numFmtId="0" hierarchy="8" level="32767"/></cacheFields><extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}" {{x14}}><x14:pivotCacheDefinition pivotCacheId="1777882772"/></ext></extLst></pivotCacheDefinition>
            """;
        SheetParts.Add(book.Package, book.PartName, "/xl/pivotCache/pivotCacheDefinition1.xml", Encoding.UTF8.GetBytes(cache), book.PivotRelationship("pivotCacheDefinition"), types + "pivotCacheDefinition+xml");
        SheetParts.Add(book.Package, book.PartName, "/xl/pivotTables/pivotTable1.xml", Encoding.UTF8.GetBytes(definition), book.PivotRelationship("pivotTable"), types + "pivotTable+xml");
        SheetParts.Relate(book.Package, "/xl/pivotTables/pivotTable1.xml", "/xl/pivotCache/pivotCacheDefinition1.xml", book.PivotRelationship("pivotCacheDefinition"));
        XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart", c15 = "http://schemas.microsoft.com/office/drawing/2012/chart";
        chart.Change(() => chart.Root.Add(new XElement(c + "extLst", new XElement(c + "ext", new XAttribute("uri", "{723BEF56-08C2-4564-9609-F4CBC75E7E54}"),
            new XElement(c15 + "pivotSource", new XElement(c15 + "name", "[Saved.xlsx]PivotChartTable1"), new XElement(c15 + "fmtId", new XAttribute("val", 0)))))));
        book.Save(path);

        using var opened = Workbook.Open(path);
        opened.Culture = Culture.DeDE;
        Is("the tables of the sheets", 0, opened.PivotTables.Count);
        var table = opened.SheetlessPivotTables.Single();
        Is("its name", "PivotChartTable1", table.Name);
        Is("it stands on no sheet", (false, -1), (table.OnSheet, table.Sheet.Index));
        Is("its cells", "Summe von N|Spaltenbeschriftungen|||Zeilenbeschriftungen|Cx|Cy|Gesamtergebnis|Ax|14|22|36|Ay|46|54|100|Az|78|86|164|Gesamtergebnis|138|162|300", Shown(table));
        Is("the cache counts it", 1, table.Cache.PivotTables.Count);
        Refused<InvalidOperationException>("laid out without the data model", () => table.RowGrandTotals = false);
        var parts = opened.Package.PartNames.ToDictionary(p => p, p => opened.Package.ReadBytes(p));
        opened.Save(path + ".again.xlsx");
        using (var again = Workbook.Open(path + ".again.xlsx"))
            Is("saved as it was", 0, parts.Count(p => !again.Package.ReadBytes(p.Key).AsSpan().SequenceEqual(p.Value)));

        // With something that calculates the values the table is laid out as any other, and its chart follows.
        opened.PivotAnswers = t => t.OnSheet ? null : new Model();
        opened.History.Begin("no totals");
        table.RowGrandTotals = false;
        Is("laid out by the model", "Summe von N|Spaltenbeschriftungen||Zeilenbeschriftungen|Cy|Cx|Az|201|200|Ax|1|0|Gesamtergebnis|202|200", Shown(table));
        var shown = opened.Sheets[0].Charts.Single();
        Is("its chart follows", "Cy: Az=201, Ax=1; Cx: Az=200, Ax=0", string.Join("; ", shown.Root.Descendants(c + "ser").Select(s => s.Element(c + "tx")!.Value + ": "
            + string.Join(", ", s.Element(c + "cat")!.Descendants(c + "v").Zip(s.Element(c + "val")!.Descendants(c + "v")).Select(p => p.First.Value + "=" + p.Second.Value)))));
        opened.PivotAnswers = null;
        opened.Save(path + ".laid.xlsx");
        using (var laid = Workbook.Open(path + ".laid.xlsx"))
        {
            laid.Culture = Culture.DeDE;
            Is("saved as laid out", Shown(table), Shown(laid.SheetlessPivotTables.Single()));
        }
        opened.History.Undo();
        Is("undone", "36", opened.SheetlessPivotTables.Single().Sheet["D3"].ToString());
        opened.DeleteSheet(opened.AddSheet("Another"));
        Is("its cache stays where a sheet goes", 1, opened.Package.Relationships(opened.PartName).Count(r => r.Is("pivotCacheDefinition")));
    }

    static string Shown(PivotTable table)
    {
        var place = table.TableRange;
        return string.Join("|", Enumerable.Range(place.Row, place.Rows).SelectMany(r => Enumerable.Range(place.Column, place.Columns).Select(c => table.Sheet.Text(r, c))));
    }

    /// <summary>Values as a data model might give them: two of the three rows, the last first, and the columns turned.</summary>
    sealed class Model : PivotAnswers
    {
        public override IEnumerable<int> Items(bool rows, PivotLayout.Node around, int field) => rows ? [2, 0] : [1, 0];

        public override CellValue Value(PivotLayout layout, PivotLayout.Line row, PivotLayout.Line column, int data)
        {
            int[] r = row.Type == "grand" ? [2, 0] : [row.Node.Place], c = column.Type == "grand" ? [1, 0] : [column.Node.Place];
            return r.Sum(i => c.Sum(j => 100 * i + j));
        }
    }

    // ---------------------------------------------------------------- printing

    /// <summary>The print titles a table gives its sheet: from the next layout on, not for one that is only opened, and only where the sheet has none (measured: printed by Excel).</summary>
    void Titles()
    {
        var book = Records();
        var sheet = book.AddSheet("P");
        var table = sheet.AddPivotTable("B5", "Data!A1:C13");
        table.PlaceFields(["Region", "Product"]);
        table.AddDataField("Amount");
        table.SetForm(PivotForm.Tabular);
        Is("no titles", null, new SheetPrint(sheet).Settings.TitleRows);
        table.PrintTitles = true;
        table.Cache.Refresh();
        Is<((int, int)?, (int, int)?)>("titles of the table", ((4, 4), (1, 2)), (new SheetPrint(sheet).Settings.TitleRows, new SheetPrint(sheet).Settings.TitleColumns));
        sheet.SetPrintTitles("1:1", null);
        Is<((int, int)?, (int, int)?)>("titles of the sheet", ((0, 0), null), (new SheetPrint(sheet).Settings.TitleRows, new SheetPrint(sheet).Settings.TitleColumns));
        sheet.SetPrintTitles(null, null);
        var other = sheet.AddPivotTable("H5", table.Cache);
        Refused<InvalidOperationException>("titles of two tables", () => other.PrintTitles = true);
        using var opened = Workbook.Open(book.ToArray());
        Is("no titles when opened", ((int, int)?)null, new SheetPrint(opened.Sheet("P")!).Settings.TitleRows);
    }

    // ---------------------------------------------------------------- formats that follow

    /// <summary>The formats of a table's parts go with it: when rows and columns are inserted before it, and with a copy of its sheet, which has them as its own.</summary>
    void Followed()
    {
        var book = Records();
        var sheet = book.AddSheet("P");
        var table = sheet.AddPivotTable("A3", "Data!A1:C13");
        table.PlaceFields(["Region"]);
        table.AddDataField("Amount");
        table.Format("Region[South]", new FormatChange { Bold = true });
        string Bold(Worksheet on, PivotTable of) =>
            string.Join(" ", Enumerable.Range(of.TableRange.Row, of.TableRange.Rows).SelectMany(r => Enumerable.Range(of.TableRange.Column, of.TableRange.Columns).Where(c => on.Style(r, c).Font.Bold).Select(c => new CellRef(r, c).ToString())));
        Is("given", "A5 B5", Bold(sheet, table));
        sheet.InsertRows(0, 2);
        sheet.InsertColumns(0, 1);
        table = sheet.PivotTables[0];
        table.Cache.Refresh();
        Is("moved", "B7 C7", Bold(sheet, table));
        var copy = book.CopySheet(sheet);
        copy.PivotTables[0].Format("Region[North]", new FormatChange { Bold = true });
        Is("the copy's own", ("B6 C6 B7 C7", "B7 C7"), (Bold(copy, copy.PivotTables[0]), Bold(sheet, sheet.PivotTables[0])));
        // An item that comes new to a table stands behind the others.
        book.Sheets[0]["A2"] = "Alone";
        table.Cache.Refresh();
        Is("both laid out anew", ("B6 C6 B7 C7", "B7 C7", 6), (Bold(copy, copy.PivotTables[0]), Bold(sheet, sheet.PivotTables[0]), copy.PivotTables[0].TableRange.Rows));
    }

    /// <summary>A workbook with records of three regions with four products each.</summary>
    static Workbook Records()
    {
        var book = Workbook.Create("Data");
        book.Culture = Culture.DeDE;
        var data = book.Sheets[0];
        (data["A1"], data["B1"], data["C1"]) = ("Region", "Product", "Amount");
        for (var i = 0; i < 12; i++)
        {
            data.SetValue(i + 1, 0, new[] { "North", "South", "West" }[i % 3]);
            data.SetValue(i + 1, 1, "P" + i / 3);
            data.SetValue(i + 1, 2, i + 1);
        }
        return book;
    }
}
