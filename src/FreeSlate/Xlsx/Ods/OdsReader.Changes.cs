using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Sharing;

namespace FreeSlate.Xlsx.Ods;

// The changes a spreadsheet keeps (table:tracked-changes): a workbook that is shared keeps such a history.
sealed partial class OdsReader
{
    /// <summary>The changes the file keeps; null for one that keeps none.</summary>
    XElement? changes;

    /// <summary>Whether a password is asked for before the keeping of changes is ended.</summary>
    bool historyLocked;

    /// <summary>The sheet made of a table, by the table's place in the file.</summary>
    Worksheet? SheetOf(Workbook book, int place)
    {
        var sheet = sheets.FindIndex(s => s.Table == place) is >= 0 and var at && at < book.Sheets.Count ? book.Sheets[at] : null;
        sheet?.Load();
        return sheet;
    }

    void History(Workbook book)
    {
        if (changes == null || (string?)changes.Attribute(OdsNs.XTable + "track-changes") == "false")
            return;
        var accepted = new HashSet<int>();
        book.Adopt(records => changes.HasElements ? OdsChanges.Read(changes, book, n => SheetOf(book, n), Held, records, accepted) ?? [] : [], accepted, historyLocked);
    }

    /// <summary>What a cell of the history held.</summary>
    OdsHeld? Held(XElement cell)
    {
        string? Said(string name) => (string?)cell.Attribute(OdsNs.XOffice + name);
        if ((string?)cell.Attribute(OdsNs.XTable + "formula") is { } formula && (string?)cell.Attribute(OdsNs.XTable + "matrix-covered") != "true" && OdsFormulas.Read(formula.Replace("[#REF!]", "[.#REF!]", StringComparison.Ordinal), renamed) is { } read)
            return new OdsHeld(new LoggedCell(default, CellValue.Empty, null, read), cell.Element(Docx.Wml.Own + "formula")?.Value is { Length: > 0 and <= 8192 } then && FormulaParser.TryParse(then, 0, 0) != null ? then : null);
        var text = string.Join("\n", cell.Elements(OdsNs.XText + "p").Select(p => p.Value));
        CellValue value = Said("value-type") switch
        {
            "float" or "percentage" or "currency" when double.TryParse(Said("value"), NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number) => number,
            "date" when Said("date-value") is { } date && Serial(date) is { } serial => serial,
            "time" when Said("time-value") is { } time && Duration(time) is { } days => days,
            "boolean" => Said("boolean-value") == "true",
            _ when (Said("string-value") ?? text) is { Length: > 0 } said => said.Length > MaxText ? said[..MaxText] : said,
            _ => CellValue.Empty,
        };
        return value.Kind == ValueKind.Empty ? null : new OdsHeld(new LoggedCell(default, value, null, null));
    }
}
