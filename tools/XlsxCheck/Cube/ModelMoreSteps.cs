using System.Globalization;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Model;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Cube;

/// <summary>
/// What tables on the data model do beyond the scripts of questions/make: formulas for cells pointed at, filters that move with the day, groups of
/// dates, sets, charts without a table and what comes of it when the model changes.
/// </summary>
sealed partial class ModelMoreSteps : SmallSteps
{
    public override string Name => "modelmore";

    public override void Run(string folder)
    {
        PointedAt();
        PointedAtInTheModel();
        Periods();
        Grouped();
        Sets();
        Charts();
        SlicedCharts();
        Typed();
        Jumps();
        Unlisted();
        AsBinary();
    }

    /// <summary>A workbook with the model of questions/cube/models/shop.txt and a sheet for tables.</summary>
    static (Workbook Book, Worksheet Sheet) Shop()
    {
        var book = Workbook.Create("P");
        book.WriteModel(CubeBook.Read("shop").Build());
        book.Culture = Culture.Get("de-DE");
        return (book, book.Sheets[0]);
    }

    /// <summary>What Excel wrote into a cell when = was typed there and the value of a pivot table gone to with the arrow keys (asked by posting the keys to a window beside the screens).</summary>
    void PointedAt()
    {
        var book = Workbook.Create("Data");
        var data = book.Sheets[0];
        string[] heads = ["Region", "Product", "Day", "Qty", "Amount", "Paid"];
        for (var c = 0; c < heads.Length; c++)
            data[0, c] = heads[c];
        for (var r = 0; r < 24; r++)
        {
            data[r + 1, 0] = new[] { "East", "West", "South" }[r % 3];
            if (r % 7 != 6)
                data[r + 1, 1] = new[] { "Apples", "Pears", "It's \"new\"" }[r / 2 % 3];
            data[r + 1, 2] = 45296 + r * 25 + (r % 2 == 0 ? 0 : 0.25);
            data[r + 1, 3] = r % 4 + 1.5;
            data[r + 1, 4] = 10.5 * r + 1;
            data[r + 1, 5] = r % 2 == 0;
        }
        data.Format("C2:C25", new FormatChange { NumberFormat = "yyyy-mm-dd" });

        var one = book.AddSheet("One").AddPivotTable("A3", "Data!A1:F25");
        one.AddRowField("Product");
        one.AddRowField("Region").Caption = "Area";
        one.AddDataField("Amount", caption: "Turnover");
        one.RowFields[1].Item("East")!.Caption = "Osten";
        Told(one, "B4", "GETPIVOTDATA(\"Amount\",$A$3,\"Product\",\"Apples\")");
        Told(one, "B5", "GETPIVOTDATA(\"Amount\",$A$3,\"Area\",\"Osten\",\"Product\",\"Apples\")");
        Told(one, "B8", "GETPIVOTDATA(\"Amount\",$A$3,\"Area\",\"South\",\"Product\",\"It's \"\"new\"\"\")");
        Told(one, "B13", "GETPIVOTDATA(\"Amount\",$A$3,\"Product\",)");
        Told(one, "B16", "GETPIVOTDATA(\"Amount\",$A$3,\"Area\",\"West\",\"Product\",)");
        Told(one, "B17", "GETPIVOTDATA(\"Amount\",$A$3)");
        Is("pointed at: a label", null, one.DataFormula("A5"));
        Is("pointed at: beside the table", null, one.DataFormula("D5"));
        Is("pointed at: from another sheet", "GETPIVOTDATA(\"Amount\",One!$A$3,\"Product\",\"Apples\")", one.DataFormula("B4", data));

        var two = book.AddSheet("Two").AddPivotTable("A3", "Data!A1:F25");
        two.AddRowField("Day");
        two.AddRowField("Region");
        two.AddDataField("Amount");
        two.AddDataField("Amount", PivotFunction.Average);
        two.AddDataField("Qty");
        Told(two, "B4", "GETPIVOTDATA(\"Sum of Amount\",$A$3,\"Day\",DATE(2024,1,5))");
        Told(two, "C5", "GETPIVOTDATA(\"Average of Amount2\",$A$3,\"Region\",\"East\",\"Day\",DATE(2024,1,5))");
        Told(two, "D6", "GETPIVOTDATA(\"Sum of Qty\",$A$3,\"Day\",DATE(2024,1,30)+TIME(6,0,0))");

        var three = book.AddSheet("Three").AddPivotTable("A3", "Data!A1:F25");
        three.AddRowField("Paid");
        three.AddRowField("Day").GroupDates(PivotGroupBy.Quarters, PivotGroupBy.Days, PivotGroupBy.Hours);
        three.AddDataField("Amount");
        Told(three, "B5", "GETPIVOTDATA(\"Amount\",$A$3,\"Paid\",FALSE,\"Quarters (Day)\",1)");
        Told(three, "B7", "GETPIVOTDATA(\"Amount\",$A$3,\"Paid\",FALSE,\"Hours (Day)\",6,\"Days (Day)\",14,\"Quarters (Day)\",1)");

        var four = book.AddSheet("Four").AddPivotTable("A3", "Data!A1:F25");
        four.AddRowField("Amount").GroupNumbers(50);
        four.AddRowField("Qty");
        four.AddDataField("Paid", PivotFunction.Count);
        Told(four, "B4", "GETPIVOTDATA(\"Paid\",$A$3,\"Amount\",1)");
        Told(four, "B5", "GETPIVOTDATA(\"Paid\",$A$3,\"Qty\",1.5,\"Amount\",1)");
    }

    void PointedAtInTheModel()
    {
        var (book, sheet) = Shop();
        var table = sheet.AddPivotTable("A3", book.Model);
        table.AddColumnField("Dates[Calendar]");
        table.AddDataField("[Total]");
        table.AddRowField("Products[Color]").Caption = "Colour";
        table.AddRowField("Dates[Weekday]");
        table.ColumnFields[0].Items.First(i => i.UniqueName == "[Dates].[Calendar].[Year].&[2023]").ShowDetail = true;
        table.DataFields[0].Caption = "Turnover";
        const string total = "GETPIVOTDATA(\"[Measures].[Total]\",$A$3,\"[Dates].[Calendar]\",\"[Dates].[Calendar].[Year].";
        const string color = "\"[Products].[Color]\",\"[Products].[Color].&\",\"[Dates].[Weekday]\",\"[Dates].[Weekday].&";
        Told(table, "B8", total + "&[2022]\"," + color + "[2]\")");
        Told(table, "C8", total + "&[2023].&[Q1]\"," + color + "[2]\")", 0);
        Told(table, "G9", total + "&[2023]\"," + color + "[3]\")");
        Told(table, "H8", total + "&[2024]\"," + color + "[2]\")");
    }

    /// <summary>The formula for a cell is as wanted, and gives what the cell shows.</summary>
    void Told(PivotTable table, string cell, string wanted, double? shown = null)
    {
        var name = $"pointed at {table.Sheet.Name} {cell}";
        Is(name, wanted, table.DataFormula(cell));
        var value = table.Sheet.Workbook.Evaluate("=" + wanted, table.Sheet);
        Is(name + ": the value", (shown ?? table.Sheet[cell].Number).ToString("G12", CultureInfo.InvariantCulture), value.IsNumber ? value.Number.ToString("G12", CultureInfo.InvariantCulture) : value.ToString());
    }
}
