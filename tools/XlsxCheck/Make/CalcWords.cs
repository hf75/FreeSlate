using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Excel;

namespace XlsxCheck.Make;

/// <summary>
/// Words for how a workbook is calculated and what it says of itself (scripts 24-…): <c>book key=value …</c> its
/// settings, <c>put A1 5</c> a value or a formula without calculating the rest, <c>calculate [sheet | A1:B2]</c>,
/// <c>what-if D1:E3 row=A1 column=A2</c> a data table. The facts of a workbook whose first sheet is named "Values" tell
/// the values of its cells too.
/// </summary>
public sealed class CalcWords : MakeWords
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    static bool On(string text) => text == "1";

    /// <summary>The engine's workbook a line of these words was done in.</summary>
    readonly WeakReference made = new(null);

    /// <summary>Excel calculates what waits before it saves, unless it is told not to: also data tables that are calculated only when asked for.</summary>
    public override void Finish(Workbook book)
    {
        if (ReferenceEquals(made.Target, book) && book.CalculatesBeforeSaving && book.NeedsCalculation)
            book.Calculate();
    }

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        if (line.Op is "book" or "put")
            made.Target = book;
        switch (line.Op)
        {
            case "book":
                foreach (var (key, value) in line.Named)
                    Set(book, key, value);
                return true;
            case "put":
                {
                    var cell = CellRef.Parse(line[0]);
                    if (line[1].StartsWith('='))
                    {
                        // Typed in English: with the format the formula brings along.
                        var culture = book.Culture;
                        book.Culture = Culture.EnUS;
                        sheet.Enter(cell.Row, cell.Column, line[1]);
                        book.Culture = culture;
                        // A formula has its value at once, whatever else waits.
                        sheet.Calculate(line[0]);
                    }
                    else
                        sheet.SetValue(cell.Row, cell.Column, !line.Quoted.Contains(1) && double.TryParse(line[1], NumberStyles.Float, Invariant, out var number) ? number : line[1]);
                    // Excel calculates after every change by itself, unless it is told not to.
                    if (book.CalculationMode != CalculationMode.Manual)
                        book.Recalculate();
                    return true;
                }
            case "calculate":
                if (line.Words.Count == 0)
                    book.Calculate();
                else if (line[0] == "sheet")
                    sheet.Calculate();
                else
                    sheet.Calculate(line[0]);
                return true;
            case "what-if":
                sheet.SetDataTable(line[0], line.Get("row"), line.Get("column"));
                if (book.CalculationMode != CalculationMode.Manual)
                    book.Recalculate();
                return true;
            case "copy-to":
                sheet.CopyCells(line[0], line[1]);
                if (book.CalculationMode != CalculationMode.Manual)
                    book.Recalculate();
                return true;
            default:
                return false;
        }
    }

    static void Set(Workbook book, string key, string value)
    {
        switch (key)
        {
            case "mode":
                book.CalculationMode = value switch { "manual" => CalculationMode.Manual, "tables" => CalculationMode.AutomaticExceptTables, _ => CalculationMode.Automatic };
                break;
            case "before-saving":
                book.CalculatesBeforeSaving = On(value);
                break;
            case "everything":
                book.CalculatesEverything = On(value);
                break;
            case "displayed":
                book.PrecisionAsDisplayed = On(value);
                break;
            case "from-1904":
                book.Date1904 = On(value);
                break;
            case "objects":
                book.ObjectDisplay = Enum.Parse<ObjectDisplay>(value, ignoreCase: true);
                break;
            case "links":
                book.LinkUpdate = value switch { "never" => LinkUpdate.Never, "always" => LinkUpdate.Always, _ => LinkUpdate.AsUserSet };
                break;
            case "link-values":
                book.SaveLinkValues = On(value);
                break;
            case "backup":
                book.KeepsBackup = On(value);
                break;
            case "table-borders":
                book.InactiveTableBorders = On(value);
                break;
            case "pivot-list":
                book.PivotFieldList = On(value);
                break;
            case "pivot-filter":
                book.PivotChartFilter = On(value);
                break;
            case "compatibility":
                book.ChecksCompatibility = On(value);
                break;
            case "recovers":
                book.AutoRecovers = On(value);
                break;
            case "charts-track":
                book.ChartsTrackCells = On(value);
                break;
            default:
                throw new InvalidDataException($"'{key}' is no setting of a workbook.");
        }
        if (book.CalculationMode != CalculationMode.Manual)
            book.Recalculate();
    }

    /// <summary>The workbook of the block that is being asked.</summary>
    static readonly WeakReference Asked = new(null);

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        if (line.Op is "book" or "put" && !ReferenceEquals(Asked.Target, (object)book))
        {
            // The checks' Excel does not calculate before it saves: here each block says so itself.
            app.CalculateBeforeSave = true;
            Asked.Target = (object)book;
        }
        switch (line.Op)
        {
            case "book":
                foreach (var (key, value) in line.Named)
                    Set(app, book, key, value);
                return true;
            case "put":
                {
                    dynamic cell = sheet.Range[line[0]];
                    if (!line.Quoted.Contains(1) && double.TryParse(line[1], NumberStyles.Float, Invariant, out var number))
                        cell.Value2 = number;
                    else
                        cell.Formula = line[1];
                    return true;
                }
            case "calculate":
                if (line.Words.Count == 0)
                    app.Calculate();
                else if (line[0] == "sheet")
                    sheet.Calculate();
                else
                    sheet.Range[line[0]].Calculate();
                return true;
            case "what-if":
                sheet.Range[line[0]].Table(line.Get("row") is { } row ? sheet.Range[row] : Type.Missing, line.Get("column") is { } column ? sheet.Range[column] : Type.Missing);
                return true;
            case "copy-to":
                sheet.Range[line[0]].Copy(sheet.Range[line[1]]);
                return true;
            default:
                return false;
        }
    }

    static void Set(dynamic app, dynamic book, string key, string value)
    {
        switch (key)
        {
            case "mode":
                app.Calculation = value switch { "manual" => -4135, "tables" => 2, _ => -4105 };
                break;
            case "before-saving":
                app.CalculateBeforeSave = On(value);
                break;
            case "everything":
                book.ForceFullCalculation = On(value);
                break;
            case "displayed":
                book.PrecisionAsDisplayed = On(value);
                break;
            case "from-1904":
                book.Date1904 = On(value);
                break;
            case "objects":
                book.DisplayDrawingObjects = value switch { "placeholders" => 2, "none" => 3, _ => -4104 };
                break;
            case "links":
                book.UpdateLinks = value switch { "never" => 2, "always" => 3, _ => 1 };
                break;
            case "link-values":
                book.SaveLinkValues = On(value);
                break;
            case "backup":
                // A property of a copy to be saved: SaveAs gives it, which the scripts leave to Excel's default.
                throw new InvalidDataException("Excel gives a backup only while it saves.");
            case "table-borders":
                book.InactiveListBorderVisible = On(value);
                break;
            case "pivot-list":
                book.ShowPivotTableFieldList = On(value);
                break;
            case "pivot-filter":
                book.ShowPivotChartActiveFields = On(value);
                break;
            case "compatibility":
                book.CheckCompatibility = On(value);
                break;
            case "recovers":
                book.EnableAutoRecover = On(value);
                break;
            case "charts-track":
                book.ChartDataPointTrack = On(value);
                break;
            default:
                throw new InvalidDataException($"'{key}' is no setting of a workbook.");
        }
    }

    /// <summary>What Excel writes without being asked, or gives every new workbook.</summary>
    static readonly HashSet<string> Usual = ["calcId", "codeName", "defaultThemeVersion", "filterPrivacy", "iterateCount", "iterateDelta", "iterate"];

    public override IEnumerable<string> Facts(ZipArchive file)
    {
        if (Read(file, "xl/workbook.xml") is not { } book)
            yield break;
        var main = book.Name.Namespace;
        foreach (var name in new[] { "workbookPr", "calcPr", "fileRecoveryPr" })
        {
            foreach (var attribute in book.Element(main + name)?.Attributes().Where(a => !a.IsNamespaceDeclaration && !Usual.Contains(a.Name.LocalName)).OrderBy(a => a.Name.LocalName, StringComparer.Ordinal) ?? Enumerable.Empty<XAttribute>())
                yield return $"{name} {attribute.Name.LocalName}={attribute.Value}";
        }
        var sheets = book.Element(main + "sheets")!.Elements().ToList();
        // The scripts about pivot tables have a sheet of this name too, and tell its values themselves.
        if ((string?)sheets[0].Attribute("name") != "Values" || file.Entries.Any(e => e.FullName.StartsWith("xl/pivot", StringComparison.Ordinal)))
            yield break;
        var relations = Read(file, "xl/_rels/workbook.xml.rels")!.Elements().ToDictionary(r => (string)r.Attribute("Id")!, r => (string)r.Attribute("Target")!);
        var texts = Read(file, "xl/sharedStrings.xml")?.Elements().Where(e => e.Name.LocalName == "si").Select(e => string.Concat(e.Descendants().Where(t => t.Name.LocalName == "t").Select(t => t.Value))).ToList() ?? [];
        foreach (var sheet in sheets)
        {
            var target = relations[(string)sheet.Attributes().First(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)!];
            foreach (var cell in Read(file, target.StartsWith('/') ? target[1..] : "xl/" + target)?.Descendants().Where(e => e.Name.LocalName == "c") ?? [])
            {
                var value = (string?)cell.Elements().FirstOrDefault(e => e.Name.LocalName == "v");
                var formula = cell.Elements().FirstOrDefault(e => e.Name.LocalName == "f");
                if (value == null && formula == null)
                    continue;
                var shown = (string?)cell.Attribute("t") switch
                {
                    "s" => $"'{texts[int.Parse(value!, Invariant)]}'",
                    "str" => $"'{value}'",
                    "b" => value == "1" ? "TRUE" : "FALSE",
                    "e" => value,
                    _ => value == null ? "nothing" : double.Parse(value, Invariant).ToString("R", Invariant),
                };
                var made = formula == null ? "" : (string?)formula.Attribute("t") == "dataTable" ? $" from table {(string?)formula.Attribute("r1")} {(string?)formula.Attribute("r2")}".TrimEnd() : $" from {formula.Value}";
                yield return $"value {(string?)sheet.Attribute("name")}!{(string?)cell.Attribute("r")} {shown}{made}";
            }
        }
    }

    static XElement? Read(ZipArchive file, string part)
    {
        if (file.GetEntry(part) is not { } entry)
            return null;
        using var stream = entry.Open();
        return XDocument.Load(stream).Root;
    }
}
