using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Calc;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>
/// Another workbook formulas refer to ([1]Sheet1!A1), as the file knows it: its sheets' names, and the values its
/// cells had when the file was saved. The engine does not open the other workbook; formulas calculate with the
/// values kept, as Excel does while the other workbook is closed.
/// </summary>
sealed class ExternalBook
{
    /// <summary>Where the workbook lies, as the file has it: an address (file:///, https://) or a path beside this workbook's.</summary>
    public string? Address;

    public readonly List<string> Sheets = [];

    /// <summary>The kept values by sheet (its number in <see cref="Sheets"/>) and cell.</summary>
    public readonly Dictionary<int, Dictionary<long, Value>> Cells = [];

    /// <summary>The sheets (their numbers) that could not be read when the values were last brought over: a reference to one is #REF!.</summary>
    public readonly HashSet<int> Failed = [];

    /// <summary>The other workbook's names: the formula each stands for, and the sheet it belongs to (-1 for the workbook's).</summary>
    public readonly List<(string Name, int Sheet, string? Formula)> Names = [];

    public int SheetIndex(string name) => Sheets.FindIndex(s => string.Equals(s, name, StringComparison.OrdinalIgnoreCase));
}

/// <summary>The other workbooks a workbook's formulas refer to, by their number in formulas ([1] is the first).</summary>
sealed class ExternalLinks
{
    readonly List<ExternalBook?> books = [];

    /// <summary>Those that are no workbooks but the files of linked objects: where each lies and the program it belongs to.</summary>
    readonly Dictionary<int, (string Address, string Program)> objects = [];

    public ExternalLinks(Workbook book, string part, XDocument markup)
    {
        var root = markup.Root!;
        var main = root.Name.Namespace;
        foreach (var reference in root.Element(main + "externalReferences")?.Elements(main + "externalReference") ?? [])
        {
            var id = reference.Attributes().FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None)?.Value;
            var relationship = id == null ? null : book.Package.Relationship(part, id);
            (string Address, string Program)? linked = null;
            books.Add(relationship is { External: false } && book.Package.Exists(relationship.Target) ? Read(book, relationship.Target, out linked) : null);
            if (linked is { } found)
                objects[books.Count] = found;
        }
    }

    static ExternalBook? Read(Workbook book, string part, out (string Address, string Program)? linked)
    {
        linked = null;
        XElement root;
        try
        {
            root = book.Package.ReadXml(part).Root!;
        }
        catch (System.Xml.XmlException)
        {
            return null;
        }
        var main = root.Name.Namespace;
        if (root.Element(main + "externalBook") is not { } external)
        {
            if (root.Element(main + "oleLink") is { } file && book.Package.Relationships(part).FirstOrDefault(r => r.External) is { } target)
                linked = (target.Target, (string?)file.Attribute("progId") ?? "");
            return null;
        }
        var result = new ExternalBook { Address = book.Package.Relationships(part).FirstOrDefault(r => r.External)?.Target };
        foreach (var sheet in external.Element(main + "sheetNames")?.Elements(main + "sheetName") ?? [])
            result.Sheets.Add(XString.Decode((string?)sheet.Attribute("val") ?? ""));
        foreach (var name in external.Element(main + "definedNames")?.Elements(main + "definedName") ?? [])
        {
            if ((string?)name.Attribute("name") is { } text)
                result.Names.Add((text, (string?)name.Attribute("sheetId") is { } s && int.TryParse(s, out var sheetId) ? sheetId : -1, (string?)name.Attribute("refersTo")));
        }
        foreach (var data in external.Element(main + "sheetDataSet")?.Elements(main + "sheetData") ?? [])
        {
            if (!int.TryParse((string?)data.Attribute("sheetId"), out var sheetId))
                continue;
            if ((string?)data.Attribute("refreshError") is "1" or "true")
                result.Failed.Add(sheetId);
            if (!result.Cells.TryGetValue(sheetId, out var cells))
                result.Cells[sheetId] = cells = [];
            foreach (var row in data.Elements(main + "row"))
            {
                foreach (var cell in row.Elements(main + "cell"))
                {
                    if ((string?)cell.Attribute("r") is not { } at || !CellRef.TryParse(at, out var place) || cell.Element(main + "v") is not { } v)
                        continue;
                    cells[Grid.Key(place.Row, place.Column)] = ((string?)cell.Attribute("t") ?? "n") switch
                    {
                        "b" => Value.Of(v.Value is "1" or "true"),
                        "e" => CellErrors.TryParse(v.Value, out var error) ? Value.Fail(error) : Value.BadValue,
                        "str" or "s" or "inlineStr" => Value.Of(XString.Decode(v.Value)),
                        _ => double.TryParse(v.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? Value.Raw(number) : Value.Of(XString.Decode(v.Value)),
                    };
                }
            }
        }
        return result;
    }

    /// <summary>Where the file of a linked object lies that names it by its number, and the program it belongs to; null where the workbook does not say.</summary>
    public (string Address, string Program)? Object(string number) =>
        int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out var index) && objects.TryGetValue(index, out var known) ? known : null;

    /// <summary>How many other workbooks the file names, those it does not have a part for too.</summary>
    public int Count => books.Count;

    /// <summary>The other workbook a formula names by its number; null where the file does not have it.</summary>
    public ExternalBook? Book(string number) =>
        int.TryParse(number, NumberStyles.None, CultureInfo.InvariantCulture, out var index) && index >= 1 && index <= books.Count ? books[index - 1] : null;

    /// <summary>
    /// The kept values of a range of another workbook: one value for one cell, an array for more; #REF! where the file
    /// does not know the sheet, or knows that it could not be read (Excel's answer to both).
    /// </summary>
    public Value Values(string number, string? sheet, RangeRef range)
    {
        if (Book(number) is not { } book || sheet == null || book.SheetIndex(sheet) is not (>= 0 and var index) || book.Failed.Contains(index))
            return Value.BadReference;
        book.Cells.TryGetValue(index, out var cells);
        if (range.IsSingleCell)
            return cells != null && cells.TryGetValue(Grid.Key(range.Row, range.Column), out var single) ? single : Value.Empty;
        // Of whole columns and rows only the part with kept values is held item by item.
        var (lastRow, lastColumn) = (-1, -1);
        if (cells != null)
        {
            foreach (var key in cells.Keys)
            {
                var cell = Grid.Cell(key);
                if (!range.Contains(cell.Row, cell.Column))
                    continue;
                lastRow = Math.Max(lastRow, cell.Row);
                lastColumn = Math.Max(lastColumn, cell.Column);
            }
        }
        var (heldRows, heldColumns) = (lastRow - range.Row + 1, lastColumn - range.Column + 1);
        if (lastRow < 0)
            (heldRows, heldColumns) = (0, 0);
        if ((long)heldRows * heldColumns > ArrayValue.Largest)
            return Value.BadNumber;
        var array = new ArrayValue(range.Rows, range.Columns, heldRows, heldColumns, default);
        if (cells != null && array.HeldRows > 0)
        {
            foreach (var (key, value) in cells)
            {
                var cell = Grid.Cell(key);
                if (range.Contains(cell.Row, cell.Column))
                    array[cell.Row - range.Row, cell.Column - range.Column] = value;
            }
        }
        return Value.Of(array);
    }
}
