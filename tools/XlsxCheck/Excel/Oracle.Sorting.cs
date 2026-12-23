using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using System.Text.Json;
using XlsxCheck.Checks;

namespace XlsxCheck.Excel;

// Excel's side of the lines that sort and filter, and of the questions about the cells and the markup they leave. The
// calls go in English (LCID 1033), as a macro's do: criteria, dates and custom orders read as Visual Basic reads them.
public static partial class Oracle
{
    /// <summary>
    /// Does a line that sorts or filters. What Excel refuses (a sort through merged cells of unequal size, a filter of
    /// nothing) leaves the workbook as it was and is noted, by the line, with Excel's words.
    /// </summary>
    [SupportedOSPlatform("windows")]
    static void SortFilter(dynamic book, dynamic sheet, Step step, Dictionary<int, string> refusedSteps)
    {
        try
        {
            switch (step.Kind)
            {
                case StepKind.Sort:
                    Sort(book, sheet, step);
                    break;
                case StepKind.Filter:
                    Filter(book, sheet, step);
                    break;
                case StepKind.Advanced:
                    Advanced(sheet, step);
                    break;
                default:
                    {
                        dynamic? table = step.Target.Length > 0 ? sheet.ListObjects[step.Target] : null;
                        switch (step.Kind)
                        {
                            case StepKind.ShowAll when table != null:
                                table.AutoFilter.ShowAllData();
                                break;
                            case StepKind.ShowAll:
                                sheet.ShowAllData();
                                break;
                            case StepKind.Reapply when table != null:
                                table.AutoFilter.ApplyFilter();
                                break;
                            case StepKind.Reapply:
                                // A sheet without a filter has nothing to apply again (its AutoFilter is null).
                                dynamic? filter = sheet.AutoFilter;
                                if (filter != null)
                                    filter.ApplyFilter();
                                break;
                            case StepKind.Unfilter when table != null:
                                table.ShowAutoFilter = false;
                                break;
                            case StepKind.Unfilter:
                                sheet.AutoFilterMode = false;
                                break;
                        }
                        break;
                    }
            }
        }
        catch (Exception e) when (e is COMException or System.Reflection.TargetInvocationException { InnerException: COMException } && !ExcelSession.IsBusy(e))
        {
            refusedSteps[step.Line] = (e.InnerException ?? e).Message;
        }
    }

    /// <summary>A color as Excel's object model gives it: red, green and blue from the lowest byte up.</summary>
    static int Bgr(uint rgb) => (int)((rgb >> 16 & 0xFF) | (rgb & 0xFF00) | (rgb & 0xFF) << 16);

    static string Rgb(object bgr)
    {
        var value = Convert.ToInt64(bgr, System.Globalization.CultureInfo.InvariantCulture);
        return ((value & 0xFF) << 16 | (value & 0xFF00) | (value >> 16 & 0xFF)).ToString("X6", System.Globalization.CultureInfo.InvariantCulture);
    }

    [SupportedOSPlatform("windows")]
    static void Sort(dynamic book, dynamic sheet, Step step)
    {
        var line = SortLine.Parse(step.Text, step.Line);
        dynamic? table = Questions.IsRange(step.Target) ? null : sheet.ListObjects[step.Target];
        dynamic range = table != null ? table.Range : sheet.Range[step.Target];
        dynamic sort = table != null ? table.Sort : sheet.Sort;
        int top = range.Row, left = range.Column, rows = range.Rows.Count, columns = range.Columns.Count;
        if (line.Classic)
        {
            // Range.Sort(Key1, Order1, Key2, Type, Order2, Key3, Order3, Header, OrderCustom, MatchCase, Orientation,
            // SortMethod, DataOption1, DataOption2, DataOption3); each key the line of the range, as the Sort object's.
            var classic = new List<(string, object)>();
            for (var k = 0; k < line.Keys.Count; k++)
            {
                var key = line.Keys[k];
                classic.Add(($"Key{k + 1}", line.Columns
                    ? sheet.Range[sheet.Cells[key.Index + 1, left], sheet.Cells[key.Index + 1, left + columns - 1]]
                    : sheet.Range[sheet.Cells[top, key.Index + 1], sheet.Cells[top + rows - 1, key.Index + 1]]));
                classic.Add(($"Order{k + 1}", key.Descending ? 2 : 1));
                classic.Add(($"DataOption{k + 1}", key.Numbers ? 1 : 0));
            }
            classic.Add(("Header", line.Header switch { 1 => 1, 2 => 0, _ => 2 }));
            if (line.Keys[0].ListNumber > 0)
                classic.Add(("OrderCustom", line.Keys[0].ListNumber + 1));
            classic.Add(("MatchCase", line.MatchCase));
            classic.Add(("Orientation", line.Columns ? 2 : 1));
            ExcelSession.Call((object)range, "Sort", [.. classic]);
            return;
        }
        dynamic fields = sort.SortFields;
        fields.Clear();
        foreach (var key in line.Keys)
        {
            dynamic cells = line.Columns
                ? sheet.Range[sheet.Cells[key.Index + 1, left], sheet.Cells[key.Index + 1, left + columns - 1]]
                : sheet.Range[sheet.Cells[top, key.Index + 1], sheet.Cells[top + rows - 1, key.Index + 1]];
            var on = key.Fill != null ? 1 : key.Font != null ? 2 : key.IconSet != null || key.NoIcon ? 3 : 0;
            var arguments = new List<(string, object)> { ("Key", (object)cells), ("SortOn", on), ("Order", key.Descending ? 2 : 1), ("DataOption", key.Numbers ? 1 : 0) };
            if (key.List != null)
                arguments.Add(("CustomOrder", key.List));
            else if (key.ListNumber > 0)
                arguments.Add(("CustomOrder", key.ListNumber));
            dynamic field = ExcelSession.Call((object)fields, "Add", [.. arguments])!;
            if (key.Fill is { } fill)
                field.SortOnValue.Color = Bgr(fill);
            if (key.Font is { } font)
                field.SortOnValue.Color = Bgr(font);
            if (key.IconSet is { } set)
                field.SetIcon(book.IconSets[IconSets.Number(set)].Item[key.Icon]);
        }
        if (table == null)
        {
            sort.SetRange(range);
            // XlYesNoGuess: xlGuess 0, xlYes 1, xlNo 2.
            sort.Header = line.Header switch { 1 => 1, 2 => 0, _ => 2 };
        }
        sort.MatchCase = line.MatchCase;
        sort.Orientation = line.Columns ? 2 : 1;
        sort.Apply();
    }

    [SupportedOSPlatform("windows")]
    static void Filter(dynamic book, dynamic sheet, Step step)
    {
        var line = FilterLine.Parse(step.Text, step.Line);
        dynamic? table = Questions.IsRange(step.Target) ? null : sheet.ListObjects[step.Target];
        object range = table != null ? table.Range : sheet.Range[step.Target];
        var invariant = System.Globalization.CultureInfo.InvariantCulture;
        switch (line.Kind)
        {
            case FilterLineKind.On:
                // AutoFilter without arguments turns a filter off that is on.
                if (table != null ? !(bool)table.ShowAutoFilter : !(bool)sheet.AutoFilterMode)
                    ExcelSession.Call(range, "AutoFilter", []);
                return;
            case FilterLineKind.Clear:
                ExcelSession.Call(range, "AutoFilter", [("Field", line.Field)]);
                return;
            case FilterLineKind.Values:
                // The blanks are "=" among the values.
                ExcelSession.Call(range, "AutoFilter", [("Field", line.Field), ("Criteria1", line.Values.Select(v => (object)(v ?? "=")).ToArray()), ("Operator", 7)]);
                return;
            case FilterLineKind.Dates:
                {
                    var groups = new List<object>();
                    foreach (var (level, date) in line.Dates)
                    {
                        groups.Add(level);
                        groups.Add(date.ToString("M/d/yyyy H:mm:ss", invariant));
                    }
                    ExcelSession.Call(range, "AutoFilter", [("Field", line.Field), ("Operator", 7), ("Criteria2", groups.ToArray())]);
                    return;
                }
            case FilterLineKind.Custom:
                if (line.Values.Count == 1)
                    ExcelSession.Call(range, "AutoFilter", [("Field", line.Field), ("Criteria1", line.Values[0]!)]);
                else
                    ExcelSession.Call(range, "AutoFilter", [("Field", line.Field), ("Criteria1", line.Values[0]!), ("Operator", line.Or ? 2 : 1), ("Criteria2", line.Values[1]!)]);
                return;
            case FilterLineKind.Top:
                ExcelSession.Call(range, "AutoFilter", [("Field", line.Field), ("Criteria1", line.Count.ToString(invariant)),
                    ("Operator", line.Bottom ? line.Percent ? 6 : 4 : line.Percent ? 5 : 3)]);
                return;
            case FilterLineKind.Dynamic:
                ExcelSession.Call(range, "AutoFilter", [("Field", line.Field), ("Criteria1", line.Dynamic), ("Operator", 11)]);
                return;
            case FilterLineKind.Fill:
                ExcelSession.Call(range, "AutoFilter", [("Field", line.Field), ("Criteria1", Bgr(line.Color)), ("Operator", 8)]);
                return;
            case FilterLineKind.Font:
                ExcelSession.Call(range, "AutoFilter", [("Field", line.Field), ("Criteria1", Bgr(line.Color)), ("Operator", 9)]);
                return;
            case FilterLineKind.NoFill:
                ExcelSession.Call(range, "AutoFilter", [("Field", line.Field), ("Operator", 12)]);
                return;
            case FilterLineKind.AutomaticFont:
                ExcelSession.Call(range, "AutoFilter", [("Field", line.Field), ("Operator", 13)]);
                return;
            case FilterLineKind.Icon:
                ExcelSession.Call(range, "AutoFilter", [("Field", line.Field), ("Criteria1", (object)book.IconSets[IconSets.Number(line.IconSet!)].Item[line.Icon]), ("Operator", 10)]);
                return;
            case FilterLineKind.NoIcon:
                ExcelSession.Call(range, "AutoFilter", [("Field", line.Field), ("Operator", 14)]);
                return;
        }
    }

    [SupportedOSPlatform("windows")]
    static void Advanced(dynamic sheet, Step step)
    {
        var line = AdvancedLine.Parse(step.Text, step.Line);
        var arguments = new List<(string, object)> { ("Action", line.CopyTo != null ? 2 : 1) };
        if (line.Criteria != null)
            arguments.Add(("CriteriaRange", (object)sheet.Range[line.Criteria]));
        if (line.CopyTo != null)
            arguments.Add(("CopyToRange", (object)sheet.Range[line.CopyTo]));
        arguments.Add(("Unique", line.Unique));
        ExcelSession.Call((object)sheet.Range[step.Target], "AdvancedFilter", [.. arguments]);
    }

    /// <summary>
    /// What the cells of a range hold, row by row: the value, the formula as Excel shows it, the number format where it
    /// is not General, the fill's color where the cell has a fill, the font's color where it is not black, the note,
    /// the hyperlink.
    /// </summary>
    [SupportedOSPlatform("windows")]
    /// <summary>Where Excel leads from a cell (see <see cref="PlaceLine"/>): an address, a text, or whether a cell's value is valid.</summary>
    static string Place(Step step, dynamic sheet)
    {
        var line = PlaceLine.Read(step.Text);
        dynamic range = sheet.Range[line.Target];
        string said;
        switch (line.Kind)
        {
            case "region":
                said = (string)range.CurrentRegion.Address(false, false);
                break;
            case "end":
                said = (string)range.End(line.Word switch { "left" => -4159, "up" => -4162, "right" => -4161, _ => -4121 }).Address(false, false);
                break;
            case "complete":
                said = (string)range.AutoComplete(line.Word);
                break;
            case "valid":
                said = (bool)range.Validation.Value ? "yes" : "no";
                break;
            default:
                try
                {
                    dynamic found = line.Word switch
                    {
                        "blanks" => range.SpecialCells(4),
                        "visible" => range.SpecialCells(12),
                        "constants" or "formulas" => range.SpecialCells(line.Word == "constants" ? 2 : -4123),
                        _ => range.SpecialCells(line.Word.StartsWith("formula", StringComparison.Ordinal) ? -4123 : 2, PlaceLine.ValueOf(line.Word)),
                    };
                    var cells = new List<FreeSlate.Xlsx.RangeRef>();
                    foreach (dynamic area in found.Areas)
                        cells.Add(FreeSlate.Xlsx.RangeRef.Parse((string)area.Address(false, false)));
                    said = PlaceLine.Told(cells);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    said = "";   // no such cells
                }
                break;
        }
        return JsonSerializer.Serialize(new Dictionary<string, string> { ["q"] = step.Source, ["at"] = step.Sheet + "!" + step.Target, ["is"] = said },
            new JsonSerializerOptions { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping });
    }

    static string Cells(Step step, dynamic sheet, Dictionary<int, string> refusedOperations)
    {
        var invariant = System.Globalization.CultureInfo.InvariantCulture;
        using var buffer = new MemoryStream();
        using (var json = new Utf8JsonWriter(buffer, new JsonWriterOptions { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
        {
            json.WriteStartObject();
            json.WriteString("q", step.Source);
            json.WriteString("at", step.Sheet + "!" + step.Target);
            json.WriteStartArray("cells");
            dynamic range = sheet.Range[step.Target];
            int rows = range.Rows.Count, columns = range.Columns.Count;
            for (var r = 1; r <= rows; r++)
            {
                for (var c = 1; c <= columns; c++)
                {
                    dynamic cell = range.Cells[r, c];
                    json.WriteStartObject();
                    json.WriteString("c", (string)cell.Address(false, false));
                    json.WritePropertyName("v");
                    Write(json, cell.Value2);
                    if (cell.HasFormula is true)
                        json.WriteString("f", Convert.ToString(cell.Formula2, invariant));
                    var format = Convert.ToString(English(cell, "NumberFormat"), invariant) ?? "";
                    if (format != "General")
                        json.WriteString("fmt", format);
                    if (Convert.ToInt32(cell.Interior.Pattern, invariant) != -4142)
                        json.WriteString("fill", Rgb(cell.Interior.Color));
                    if (Convert.ToInt64(cell.Font.Color, invariant) != 0)
                        json.WriteString("font", Rgb(cell.Font.Color));
                    if (cell.Comment != null)
                        json.WriteString("note", (string)cell.Comment.Text());
                    if ((int)cell.Hyperlinks.Count > 0)
                    {
                        dynamic link = cell.Hyperlinks[1];
                        json.WriteString("link", $"{Convert.ToString(link.Address, invariant)}#{Convert.ToString(link.SubAddress, invariant)}");
                    }
                    json.WriteEndObject();
                }
            }
            json.WriteEndArray();
            if (refusedOperations.Count > 0)
            {
                json.WriteStartObject("refused");
                foreach (var (number, message) in refusedOperations.OrderBy(r => r.Key))
                    json.WriteString(number.ToString(invariant), message);
                json.WriteEndObject();
            }
            json.WriteEndObject();
        }
        return Encoding.UTF8.GetString(buffer.ToArray());
    }

    /// <summary>
    /// The markup of the sheet's filters and sorts as Excel saves it (a copy saved into a folder of the check's own,
    /// read and deleted), with the lines Excel refused so far.
    /// </summary>
    [SupportedOSPlatform("windows")]
    static string Markup(Step step, dynamic book, dynamic sheet, Dictionary<int, string> refusedSteps)
    {
        var folder = Path.Combine(Path.GetTempPath(), "XlsxCheck-oracle");
        Directory.CreateDirectory(folder);
        var file = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".xlsx");
        List<string> lines;
        try
        {
            book.SaveCopyAs(file);
            lines = step.Mode == QuestionMode.Tables ? SortFilterMarkup.Tables(File.ReadAllBytes(file), (string)sheet.Name)
                : SortFilterMarkup.Read(File.ReadAllBytes(file), (string)sheet.Name);
            // A copy kept to look at, where asked.
            if (Environment.GetEnvironmentVariable("XLSXCHECK_KEEP_MARKUP") is { Length: > 0 } keep)
                File.Copy(file, Path.Combine(keep, $"{(string)sheet.Name}-{step.Line}.xlsx"), true);
        }
        finally
        {
            File.Delete(file);
        }
        using var buffer = new MemoryStream();
        using (var json = new Utf8JsonWriter(buffer, new JsonWriterOptions { Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping }))
        {
            json.WriteStartObject();
            json.WriteString("q", step.Source);
            json.WriteString("at", step.Sheet);
            json.WriteStartArray("markup");
            foreach (var line in lines)
                json.WriteStringValue(line);
            json.WriteEndArray();
            json.WriteStartObject("refusedSteps");
            foreach (var (number, message) in refusedSteps.OrderBy(r => r.Key))
                json.WriteString(number.ToString(System.Globalization.CultureInfo.InvariantCulture), message);
            json.WriteEndObject();
            json.WriteEndObject();
        }
        return Encoding.UTF8.GetString(buffer.ToArray());
    }
}
