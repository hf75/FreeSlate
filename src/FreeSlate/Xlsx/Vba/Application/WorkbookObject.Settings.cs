using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

// How a workbook is calculated, what it shows, its links to others.
sealed partial class WorkbookObject
{
    static partial void AddSettings(VbaTypeBuilder<WorkbookObject> t)
    {
        t.Get("Date1904 As Boolean", o => o.Book.Date1904);
        t.Let("Date1904 As Boolean", async (o, _, value) =>
        {
            o.Book.Date1904 = value.ToBoolean();
            await o.Excel.Affected(o.Book);
        });
        t.Get("PrecisionAsDisplayed As Boolean", o => o.Book.PrecisionAsDisplayed);
        t.Let("PrecisionAsDisplayed As Boolean", async (o, _, value) =>
        {
            var on = value.ToBoolean();
            if (on && !o.Book.PrecisionAsDisplayed && !await o.Excel.ConfirmAsync("The numbers in the cells will be rounded to what is shown of them, for good. Do you want that?", 1 + 48, VbaMessageButton.Ok))
                return;
            o.Book.PrecisionAsDisplayed = on;
            await o.Excel.Affected(o.Book);
        });
        t.Get("CalculationVersion As Long", o => o.Book.CalculationVersion);
        t.Property("ForceFullCalculation As Boolean", o => o.Book.CalculatesEverything, (o, value) => o.Book.CalculatesEverything = value.ToBoolean());

        t.Property("SaveLinkValues As Boolean", o => o.Book.SaveLinkValues, (o, value) => o.Book.SaveLinkValues = value.ToBoolean());
        t.Property("UpdateLinks As XlUpdateLinks", o => o.Book.LinkUpdate switch { LinkUpdate.Never => 2, LinkUpdate.Always => 3, _ => 1 }, (o, value) => o.Book.LinkUpdate = value.ToInt32() switch
        {
            1 => LinkUpdate.AsUserSet,
            2 => LinkUpdate.Never,
            3 => LinkUpdate.Always,
            _ => throw ExcelErrors.CannotSet("UpdateLinks", "Workbook"),
        });
        t.Method("LinkSources([Type]) As Variant", (o, a) => ExcelApplication.LinkSources(o.Book, a.Whole(0, 1)));
        t.Method("LinkInfo(Name As String, LinkInfo As XlLinkInfo, [Type], [EditionRef]) As Variant", (o, a) => o.Excel.LinkInfo(o.Book, a[0].ToText(), a[1].ToInt32(), a.Whole(2, 1)));
        t.Method("UpdateLink([Name], [Type])", async (o, a) => await o.Excel.UpdateLinksAsync(o.Book, a[0]));
        t.Method("ChangeLink(Name As String, NewName As String, [Type As XlLinkType = 1])", async (o, a) => await o.Excel.ChangeLinkAsync(o.Book, a[0].ToText(), ExcelApplication.PathOf(a, a[1].ToText())));
        t.Method("BreakLink(Name As String, Type As XlLinkType)", async (o, a) => await o.Excel.BreakLinkAsync(o.Book, a[0].ToText()));
        t.Method("OpenLinks(Name As String, [ReadOnly], [Type])", async (o, a) => { await o.Excel.OpenAsync(ExcelApplication.PathOf(a, a[0].ToText())); });

        // Excel takes any number here without a word (measured), which changes nothing.
        t.Property("DisplayDrawingObjects As XlDisplayDrawingObjects", o => o.Book.ObjectDisplay switch { ObjectDisplay.Placeholders => 2, ObjectDisplay.None => 3, _ => -4104 }, (o, value) => o.Book.ObjectDisplay = value.ToInt32() switch
        {
            -4104 => ObjectDisplay.All,
            2 => ObjectDisplay.Placeholders,
            3 => ObjectDisplay.None,
            _ => o.Book.ObjectDisplay,
        });
        // These are no change that would have to be saved (measured).
        t.Property("InactiveListBorderVisible As Boolean", o => o.Book.InactiveTableBorders, (o, value) => o.Book.Quietly(() => o.Book.InactiveTableBorders = value.ToBoolean()));
        t.Property("ShowPivotTableFieldList As Boolean", o => o.Book.PivotFieldList, (o, value) => o.Book.Quietly(() => o.Book.PivotFieldList = value.ToBoolean()));
        t.Property("ShowPivotChartActiveFields As Boolean", o => o.Book.PivotChartFilter, (o, value) => o.Book.Quietly(() => o.Book.PivotChartFilter = value.ToBoolean()));
        t.Property("ChartDataPointTrack As Boolean", o => o.Book.ChartsTrackCells, (o, value) => o.Book.Quietly(() => o.Book.ChartsTrackCells = value.ToBoolean()));
        t.Property("CheckCompatibility As Boolean", o => o.Book.ChecksCompatibility, (o, value) => o.Book.ChecksCompatibility = value.ToBoolean());
        t.Property("EnableAutoRecover As Boolean", o => o.Book.AutoRecovers, (o, value) => o.Book.AutoRecovers = value.ToBoolean());
        t.Property("RemovePersonalInformation As Boolean", o => o.Book.RemovesPersonalInformation, (o, value) => o.Book.RemovesPersonalInformation = value.ToBoolean());
        t.Get("CreateBackup As Boolean", o => o.Book.KeepsBackup);
        t.Get("IsAddin As Boolean", o => o.Excel.IsAddIn(o.Book));
        t.Let("IsAddin As Boolean", async (o, _, value) => await o.Excel.SetAddInAsync(o.Book, value.ToBoolean()));
    }
}
