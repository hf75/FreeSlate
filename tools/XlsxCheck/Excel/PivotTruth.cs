using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using XlsxCheck.Checks;
using XlsxCheck.Pivots;

namespace XlsxCheck.Excel;

/// <summary>
/// Asks Excel about pivot tables (XlsxCheck pivottruth):
/// <list type="bullet">
/// <item>own: each script of tests/corpus/xlsx/questions/pivot is played through Excel's object model on the data the
/// engine makes for it; Excel saves the result, and what it says about its pivot tables goes next to the script
/// (name.json, texts whole: the data is ours);</item>
/// <item>corpus: each workbook of the corpus with pivot tables is copied, opened and refreshed, cache by cache, and
/// saved; the facts of its pivot tables go to questions/pivot/corpus (texts as hashes). Workbooks whose caches come
/// from outside (another workbook, a connection, OLAP, the data model) are left out, as are macro-enabled ones;</item>
/// <item>saved: the engine's results (artifacts/xlsx/pivot/engine) are opened, without repair, refreshed and saved,
/// and what Excel then finds goes beside them for the check to hold against the engine's.</item>
/// </list>
/// The workbooks Excel saves stay under artifacts/xlsx/pivot (not committed): the layout check lays their caches out.
/// </summary>
[SupportedOSPlatform("windows")]
public static class PivotTruth
{
    // XlPivotTableSourceType, XlPivotFieldOrientation, XlFileFormat
    const int Database = 1, RowField = 1, ColumnField = 2, PageField = 3, OpenXmlWorkbook = 51;

    /// <summary>The version of pivot tables Excel makes today, as its macro recorder writes it.</summary>
    const int Version = 8;

    public static string Artifacts => Path.Combine(Repo.Artifacts, "pivot");

    public static int Run(List<string> args, bool redo)
    {
        var mode = args.FirstOrDefault() ?? "own";
        var filters = args.Skip(1).ToList();
        return mode switch
        {
            "own" => Own(filters, redo),
            "corpus" => Corpus(filters, redo),
            "saved" => Saved(filters, redo),
            _ => throw new ArgumentException($"pivottruth {mode}: own, corpus or saved"),
        };
    }

    /// <summary>Takes Excel's turn: one run on this machine at a time.</summary>
    static ExcelTurn? Turn()
    {
        var turn = new ExcelTurn();
        if (!turn.WaitOne(TimeSpan.FromMinutes(30)))
        {
            Console.Error.WriteLine("pivottruth: another run has held Excel for 30 minutes; try again.");
            turn.Dispose();
            return null;
        }
        return turn;
    }

    static int Own(List<string> filters, bool redo)
    {
        var scripts = PivotScript.All(filters).Where(s => redo || !Answered(s)).ToList();
        if (scripts.Count == 0)
        {
            Console.WriteLine("pivottruth own: every script answered before");
            return 0;
        }
        var temp = Path.Combine(Path.GetTempPath(), "FreeSlate-pivot-" + Environment.ProcessId);
        Directory.CreateDirectory(temp);
        var saved = Path.Combine(Artifacts, "own");
        Directory.CreateDirectory(saved);
        using var turn = Turn();
        if (turn == null)
            return 1;
        var (done, refused, failed) = (0, 0, 0);
        try
        {
            ExcelSession? excel = null;
            try
            {
                foreach (var script in scripts)
                {
                    excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(3) };
                    var session = excel;
                    var answer = new JsonObject { ["hash"] = script.Hash, ["excel"] = session.Version };
                    var source = Path.Combine(temp, script.Name + ".xlsx");
                    var result = Path.Combine(saved, script.Name + ".xlsx");
                    try
                    {
                        if (!PivotData.All.TryGetValue(script.Data, out var make))
                            throw new FormatException($"{script.Name}: no data called {script.Data}");
                        make().Save(source);
                        if (File.Exists(result))
                            File.Delete(result);
                        var refusal = session.Step(() => Play(session, script, source, result));
                        if (refusal != null)
                        {
                            answer["refused"] = refusal;
                            refused++;
                        }
                        if (File.Exists(result))
                            answer["facts"] = JsonSerializer.SerializeToNode(PivotFacts.Read(File.ReadAllBytes(result), hashTexts: false), PivotFacts.Json);
                        done++;
                        Console.WriteLine($"  {script.Name}{(refusal != null ? ": refused: " + refusal : "")}");
                    }
                    catch (Exception e) when (e is COMException or IOException or FormatException or InvalidOperationException or TargetInvocationException
                                                  or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
                    {
                        answer["error"] = Message(e);
                        failed++;
                        Console.WriteLine($"  {script.Name} failed: {Message(e)}");
                        excel = Recover(session);
                    }
                    File.WriteAllText(Path.ChangeExtension(script.Path, ".json"), answer.ToJsonString(PivotFacts.Json) + "\n", new UTF8Encoding(false));
                }
            }
            finally
            {
                excel?.Dispose();
            }
        }
        finally
        {
            turn.Release();
            try { Directory.Delete(temp, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        Console.WriteLine($"pivottruth own: {done} scripts played ({refused} with a step Excel refused), {failed} failed");
        return failed == 0 ? 0 : 1;
    }

    static bool Answered(PivotScript script)
    {
        var path = Path.ChangeExtension(script.Path, ".json");
        if (!File.Exists(path))
            return false;
        try
        {
            var node = JsonNode.Parse(File.ReadAllText(path));
            return node?["hash"]?.GetValue<string>() == script.Hash && node["error"] == null;
        }
        catch (JsonException)
        {
            return false;
        }
    }

    /// <summary>An exception's message without the folders of this machine, for answers that are committed.</summary>
    static string Message(Exception e)
    {
        var text = (e is TargetInvocationException { InnerException: { } inner } ? inner : e).Message.Trim();
        foreach (var folder in new[] { Repo.Artifacts, Repo.Data, Repo.Root, Path.GetTempPath() })
            text = text.Replace(Path.GetFullPath(folder).TrimEnd('\\', '/'), "…", StringComparison.OrdinalIgnoreCase);
        return text;
    }

    /// <summary>Plays a script in Excel and saves the result; the refusal of the step Excel did not take, null if it took them all.</summary>
    static string? Play(ExcelSession excel, PivotScript script, string source, string result)
    {
        var book = excel.OpenInEnglish(source, local: false);
        try
        {
            var player = new Player(book);
            string? refusal = null;
            foreach (var step in script.Steps)
            {
                try
                {
                    player.Do(step);
                }
                catch (Exception e) when (e is COMException or TargetInvocationException)
                {
                    refusal = $"line {step.Line} ({step.Text}): {Message(e)}";
                    break;
                }
            }
            excel.WaitReady();
            Busy(() => ExcelSession.Call(book, "SaveAs", [("Filename", Path.GetFullPath(result)), ("FileFormat", OpenXmlWorkbook)]));
            return refusal;
        }
        finally
        {
            CloseBook(book);
        }
    }

    /// <summary>Plays the lines of a script against a workbook open in Excel, through its object model in English.</summary>
    internal sealed class Player(object book)
    {
        object? table;
        object? cache;
        object? asked;
        int tables, questions;
        readonly List<object> consolidated = [];

        internal object Table => table ?? throw new FormatException("no pivot table made yet: a 'place' line comes first");

        public void Do(PivotStep step)
        {
            switch (step.Verb)
            {
                case "source":
                    cache = Call(Get(book, "PivotCaches"), "Create", Database, SourceText(step), Version);
                    break;
                case "consolidate":
                    // The range, or a name of one, and its items.
                    consolidated.Add(new object[] { !step.Arg(0).Contains('!') ? step.Arg(0) : SourceText(step) is string text ? text : Whole(step.Arg(0)) }.Concat(step.Args[1..]).ToArray());
                    break;
                case "place" when consolidated.Count > 0:
                    {
                        const int consolidation = 3;
                        cache = Call(Get(book, "PivotCaches"), "Create", consolidation, consolidated.ToArray(), Version);
                        consolidated.Clear();
                        Do(step);
                        break;
                    }
                case "do":
                    {
                        var (target, rest) = Target(step);
                        if (rest[0] == "ChangePivotCache")
                            Call(target, rest[0], Call(Get(book, "PivotCaches"), "Create", Database, rest[1], Version)!);
                        else
                            Call(target, rest[0], [.. rest[1..].Select(Constant)]);
                        break;
                    }
                case "table" when step.Args.Length >= 2:
                    {
                        // A table (list object) over a range, named.
                        var (sheet, range) = Range(step.Arg(1));
                        var objects = Get(sheet, "ListObjects");
                        var made = Call(objects, "Add", 1, range, Type.Missing, 1);
                        Set(made, "Name", step.Arg(0));
                        break;
                    }
                case "name":
                    Call(Get(book, "Names"), "Add", step.Arg(0), "=" + step.Arg(1));
                    break;
                case "place":
                    {
                        var at = step.Arg(0);
                        var bang = at.LastIndexOf('!');
                        var sheetName = at[..bang].Trim('\'');
                        var sheets = Get(book, "Worksheets");
                        object sheet;
                        try
                        {
                            sheet = Get(sheets, "Item", sheetName)!;
                        }
                        catch (Exception e) when (e is COMException or TargetInvocationException)
                        {
                            var count = (int)Get(sheets, "Count")!;
                            sheet = Call(sheets, "Add", Type.Missing, Get(sheets, "Item", count)!)!;
                            Set(sheet, "Name", sheetName);
                        }
                        var cell = FreeSlate.Xlsx.CellRef.Parse(at.AsSpan(bang + 1));
                        var destination = Get(Get(sheet, "Cells"), "Item", cell.Row + 1, cell.Column + 1)!;
                        tables++;
                        var name = step.Args.Length > 1 ? step.Arg(1) : "PivotTable" + tables.ToString(CultureInfo.InvariantCulture);
                        table = Call(cache ?? throw new FormatException("no cache: a 'source' line comes first"), "CreatePivotTable", destination, name, Type.Missing, Version);
                        break;
                    }
                case "row":
                    Orient(step.Arg(0), RowField);
                    break;
                case "column":
                    Orient(step.Arg(0), ColumnField);
                    break;
                case "page":
                    Orient(step.Arg(0), PageField);
                    break;
                case "value":
                    {
                        var field = Call(Table, "PivotFields", step.Arg(0));
                        object function = step.Args.Length < 2 ? -4157 : step.Arg(1) == "auto" ? Type.Missing : Function(step.Arg(1));
                        Call(Table, "AddDataField", field!, step.Args.Length > 2 ? step.Arg(2) : Type.Missing, function);
                        break;
                    }
                case "layout":
                    Call(Table, "RowAxisLayout", step.Arg(0) switch { "compact" => 0, "tabular" => 1, "outline" => 2, _ => throw new FormatException(step.Text) });
                    break;
                case "set":
                    SetProperty(step);
                    break;
                case "hide":
                    Set(Call(Call(Table, "PivotFields", step.Arg(0)), "PivotItems", step.Arg(1)), "Visible", false);
                    break;
                case "show":
                    Set(Call(Call(Table, "PivotFields", step.Arg(0)), "PivotItems", step.Arg(1)), "Visible", true);
                    break;
                case "filter":
                    Set(Call(Table, "PivotFields", step.Arg(0)), "CurrentPage", step.Arg(1));
                    break;
                case "collapse":
                    Set(Call(Call(Table, "PivotFields", step.Arg(0)), "PivotItems", step.Arg(1)), "ShowDetail", false);
                    break;
                case "sort":
                    Call(Call(Table, "PivotFields", step.Arg(0)), "AutoSort", step.Arg(1) == "descending" ? 2 : 1, step.Args.Length > 2 ? step.Arg(2) : step.Arg(0));
                    break;
                case "move":
                    Set(Call(Call(Table, "PivotFields", step.Arg(0)), "PivotItems", step.Arg(1)), "Position", int.Parse(step.Arg(2), CultureInfo.InvariantCulture));
                    break;
                case "group":
                    Group(step);
                    break;
                case "calcfield":
                    Call(Get(Table, "CalculatedFields"), "Add", step.Arg(0), step.Arg(1), true);
                    break;
                case "calcitem":
                    Call(Get(Call(Table, "PivotFields", step.Arg(0)), "CalculatedItems"), "Add", step.Arg(1), step.Arg(2), true);
                    break;
                case "datapos":
                    {
                        var data = Get(Table, "DataPivotField");
                        Set(data, "Orientation", step.Arg(0) == "rows" ? RowField : ColumnField);
                        if (step.Args.Length > 1)
                            Set(data, "Position", int.Parse(step.Arg(1), CultureInfo.InvariantCulture));
                        break;
                    }
                case "refresh":
                    Call(Table, "RefreshTable");
                    break;
                case "change":
                    {
                        var (sheet, range) = Range(step.Arg(0));
                        Set(range, "Value2", Parse(step.Arg(1)));
                        break;
                    }
                case "ungroup":
                    Call(Get(Get(Get(Call(Table, "PivotFields", step.Arg(0)), "DataRange"), "Cells"), "Item", 1, 1), "Ungroup");
                    break;
                case "groupitems":
                    {
                        // The labels of the items, together.
                        var field = Call(Table, "PivotFields", step.Arg(0));
                        object? all = null;
                        foreach (var item in step.Args[1..])
                        {
                            var label = Get(Call(field, "PivotItems", item), "LabelRange")!;
                            all = all == null ? label : Call(Get(book, "Application"), "Union", all, label);
                        }
                        Call(all, "Group");
                        break;
                    }
                case "pfilter":
                    {
                        // pfilter Field type value1 [value2 | data field]: labels and dates by themselves, values and the top by a data field.
                        var type = Constants[step.Arg(1)];
                        var byValue = step.Arg(1).StartsWith("xlValue", StringComparison.Ordinal) || step.Arg(1).StartsWith("xlTop", StringComparison.Ordinal) || step.Arg(1).StartsWith("xlBottom", StringComparison.Ordinal);
                        var data = byValue ? Call(Get(Table, "DataFields"), "Item", step.Args[^1])! : Type.Missing;
                        var values = byValue ? step.Args[2..^1] : step.Args[2..];
                        object Operand(string text) => type is >= 29 and <= 36
                            ? (DateTime.Parse(text, CultureInfo.InvariantCulture) - new DateTime(1899, 12, 30)).TotalDays : Parse(text);
                        Call(Get(Call(Table, "PivotFields", step.Arg(0)), "PivotFilters"), "Add2", type, data,
                            values.Length > 0 ? Operand(values[0]) : Type.Missing, values.Length > 1 ? Operand(values[1]) : Type.Missing);
                        break;
                    }
                case "numberformat":
                    Set(Range(step.Arg(0)).Range, "NumberFormat", step.Arg(1));
                    break;
                case "ask":
                    {
                        // A formula of its own on a sheet for questions, one below the other.
                        var sheets = Get(book, "Worksheets");
                        if (asked == null)
                        {
                            asked = Call(sheets, "Add", Type.Missing, Get(sheets, "Item", (int)Get(sheets, "Count")!)!)!;
                            Set(asked, "Name", PivotFacts.Questions);
                        }
                        Set(Get(Get(asked, "Cells"), "Item", ++questions, 1), "Formula", step.Arg(0));
                        break;
                    }
                case "remove":
                    Set(Call(Table, "PivotFields", step.Arg(0)), "Orientation", 0);
                    break;
                case "removedata":
                    Set(Call(Get(Table, "DataFields"), "Item", step.Arg(0)), "Orientation", 0);
                    break;
                default:
                    throw new FormatException($"line {step.Line}: no such verb: {step.Verb}");
            }
        }

        object SourceText(PivotStep step)
        {
            if (step.Arg(0) is "table" or "name")
                return step.Arg(1);
            var (sheet, range) = Range(step.Arg(0));
            if (!step.Arg(0)[step.Arg(0).LastIndexOf('!')..].Any(char.IsAsciiDigit))
                return range;
            return $"{Get(sheet, "Name")}!{Get(range, "Address", true, true, -4150)}";
        }

        /// <summary>Whole columns by their first and last cell: ranges to consolidate are given as texts alone.</summary>
        string Whole(string columns)
        {
            var (sheet, range) = Range(columns);
            var first = (int)Get(range, "Column")!;
            return FormattableString.Invariant($"{Get(sheet, "Name")}!R1C{first}:R1048576C{first + (int)Get(Get(range, "Columns"), "Count")! - 1}");
        }

        (object Sheet, object Range) Range(string text)
        {
            var bang = text.LastIndexOf('!');
            var sheet = Get(Get(book, "Worksheets"), "Item", text[..bang].Trim('\''))!;
            return (sheet, Get(sheet, "Range", text[(bang + 1)..].Replace("$", "", StringComparison.Ordinal))!);
        }

        void Orient(string name, int orientation)
        {
            var field = Call(Table, "PivotFields", name);
            Set(field, "Orientation", orientation);
        }

        static int Function(string name) => name.ToLowerInvariant() switch
        {
            "sum" => -4157,
            "count" => -4112,
            "average" => -4106,
            "max" => -4136,
            "min" => -4139,
            "product" => -4149,
            "countnums" => -4113,
            "stddev" => -4155,
            "stddevp" => -4156,
            "var" => -4164,
            "varp" => -4165,
            _ => throw new FormatException("no such function: " + name),
        };

        /// <summary>set table|field F|data D Property value: a property as Excel's object model names it.</summary>
        void SetProperty(PivotStep step)
        {
            var (target, rest) = Target(step);
            if (rest.Length < 2)
                throw new FormatException(step.Text);
            var property = rest[0];
            if (property == "Subtotals")
            {
                // off, or the functions it shows: automatic sum count average max min product countNums stdDev stdDevp var varp.
                string[] order = ["automatic", "sum", "count", "average", "max", "min", "product", "countnums", "stddev", "stddevp", "var", "varp"];
                var flags = new object[12];
                for (var i = 0; i < 12; i++)
                    flags[i] = rest.Skip(1).Any(r => string.Equals(r, order[i], StringComparison.OrdinalIgnoreCase));
                Set(target, "Subtotals", flags);
                return;
            }
            Set(target, property, property is "NumberFormat" or "Caption" ? rest[1] : Constant(rest[1]));
        }

        /// <summary>The object a line sets or calls something of, and the words after it.</summary>
        (object Target, string[] Words) Target(PivotStep step) => step.Arg(0) switch
        {
            "table" => (Table, step.Args[1..]),
            "field" => (Call(Table, "PivotFields", step.Arg(1))!, step.Args[2..]),
            "data" => (Call(Get(Table, "DataFields"), "Item", step.Arg(1))!, step.Args[2..]),
            "item" => (Call(Call(Table, "PivotFields", step.Arg(1)), "PivotItems", step.Arg(2))!, step.Args[3..]),
            "cache" => (Get(Table, "PivotCache")!, step.Args[1..]),
            "values" => (Get(Table, "DataPivotField")!, step.Args[1..]),
            _ => throw new FormatException(step.Text),
        };

        void Group(PivotStep step)
        {
            var field = Call(Table, "PivotFields", step.Arg(0));
            var cell = Get(Get(Get(field, "DataRange"), "Cells"), "Item", 1, 1)!;
            string[] periods = ["seconds", "minutes", "hours", "days", "months", "quarters", "years"];
            // "days/7" for a number of days.
            var interval = step.Arg(1).StartsWith("days/", StringComparison.Ordinal) ? int.Parse(step.Arg(1)[5..], CultureInfo.InvariantCulture) : 0;
            if (interval > 0 || periods.Contains(step.Arg(1)))
            {
                var chosen = new object[7];
                for (var i = 0; i < 7; i++)
                    chosen[i] = interval > 0 ? periods[i] == "days" : step.Args[1..].Contains(periods[i]);
                Call(cell, "Group", true, true, interval > 0 ? interval : Type.Missing, chosen);
            }
            else
            {
                object Bound(string text) => text == "auto" ? true : double.Parse(text, CultureInfo.InvariantCulture);
                Call(cell, "Group", Bound(step.Arg(1)), Bound(step.Arg(2)), double.Parse(step.Arg(3), CultureInfo.InvariantCulture));
            }
        }
    }

    /// <summary>A word of a script as the value it stands for: a number, a logical value, a named constant of Excel, or a text.</summary>
    static object Constant(string word)
    {
        if (word is "true" or "false")
            return word == "true";
        if (word == "missing")
            return Type.Missing;
        if (int.TryParse(word, NumberStyles.Integer, CultureInfo.InvariantCulture, out var whole))
            return whole;
        if (double.TryParse(word, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            return number;
        return Constants.TryGetValue(word, out var constant) ? constant : word;
    }

    static object Parse(string word) =>
        double.TryParse(word, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : word is "true" or "false" ? word == "true" : word;

    /// <summary>Excel's named constants the scripts use.</summary>
    static readonly Dictionary<string, int> Constants = new(StringComparer.OrdinalIgnoreCase)
    {
        ["normal"] = -4143, ["difference"] = 2, ["percent"] = 3, ["percentDiff"] = 4, ["runTotal"] = 5, ["percentOfRow"] = 6,
        ["percentOfCol"] = 7, ["percentOfTotal"] = 8, ["index"] = 9, ["percentOfParentRow"] = 10, ["percentOfParentCol"] = 11,
        ["percentOfParent"] = 12, ["percentOfRunningTotal"] = 13, ["rankAscending"] = 14, ["rankDescending"] = 15,
        ["top"] = 1, ["bottom"] = 2, ["repeat"] = 2, ["norepeat"] = 1,
        ["next"] = 1, ["previous"] = 2,
        ["xlTabular"] = 0, ["xlOutline"] = 1,
        ["xlTopCount"] = 1, ["xlBottomCount"] = 2, ["xlTopPercent"] = 3, ["xlBottomPercent"] = 4, ["xlTopSum"] = 5, ["xlBottomSum"] = 6,
        ["xlValueEquals"] = 7, ["xlValueDoesNotEqual"] = 8, ["xlValueIsGreaterThan"] = 9, ["xlValueIsGreaterThanOrEqualTo"] = 10,
        ["xlValueIsLessThan"] = 11, ["xlValueIsLessThanOrEqualTo"] = 12, ["xlValueIsBetween"] = 13, ["xlValueIsNotBetween"] = 14,
        ["xlCaptionEquals"] = 15, ["xlCaptionDoesNotEqual"] = 16, ["xlCaptionBeginsWith"] = 17, ["xlCaptionDoesNotBeginWith"] = 18,
        ["xlCaptionEndsWith"] = 19, ["xlCaptionDoesNotEndWith"] = 20, ["xlCaptionContains"] = 21, ["xlCaptionDoesNotContain"] = 22,
        ["xlCaptionIsGreaterThan"] = 23, ["xlCaptionIsGreaterThanOrEqualTo"] = 24, ["xlCaptionIsLessThan"] = 25, ["xlCaptionIsLessThanOrEqualTo"] = 26,
        ["xlCaptionIsBetween"] = 27, ["xlCaptionIsNotBetween"] = 28, ["xlSpecificDate"] = 29, ["xlNotSpecificDate"] = 30, ["xlBefore"] = 31,
        ["xlBeforeOrEqualTo"] = 32, ["xlAfter"] = 33, ["xlAfterOrEqualTo"] = 34, ["xlDateBetween"] = 35, ["xlDateNotBetween"] = 36,
        ["xlAllDatesInPeriodQuarter1"] = 53, ["xlAllDatesInPeriodNovember"] = 67, ["xlDateLastYear"] = 51,
    };

    static readonly CultureInfo English = CultureInfo.GetCultureInfo("en-US");

    static object? Get(object? target, string name, params object[] args) => Com.Get(target, name, args);

    static object? Call(object? target, string name, params object[] args) => Com.Call(target, name, args);

    /// <summary>A call to Excel, made again while Excel says it is busy (a pivot table refreshing), for up to a minute.</summary>
    static T Busy<T>(Func<T> call)
    {
        for (var attempt = 0; ; attempt++)
        {
            try
            {
                return call();
            }
            catch (Exception e) when (attempt < 300 && (ExcelSession.IsBusy(e) || e is TargetInvocationException { InnerException: { } inner } && ExcelSession.IsBusy(inner)))
            {
                Thread.Sleep(200);
            }
        }
    }

    static void CloseBook(object book)
    {
        Busy(() => Call(book, "Close", false));
        Marshal.FinalReleaseComObject(book);
    }

    /// <summary>The session to go on with after a failed step: this one with its workbooks closed, or none where it cannot close them.</summary>
    static ExcelSession? Recover(ExcelSession session)
    {
        if (session.Broken)
            return null;
        try
        {
            Busy(() =>
            {
                session.CloseAll();
                return 0;
            });
            return session;
        }
        catch (Exception e) when (e is COMException or InvalidCastException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
        {
            session.Dispose();
            return null;
        }
    }

    static void Set(object? target, string name, object value) => Com.Set(target, name, value);

    /// <summary>The corpus's workbooks with pivot tables: refreshed by Excel, cache by cache, and saved.</summary>
    static int Corpus(List<string> filters, bool redo)
    {
        var folder = Path.Combine(PivotScript.Folder, "corpus");
        Directory.CreateDirectory(folder);
        var books = PivotCorpus.Books(filters);
        var temp = Path.Combine(Path.GetTempPath(), "FreeSlate-pivot-" + Environment.ProcessId);
        var saved = Path.Combine(Artifacts, "refreshed");
        var (asked, skipped, failed, there) = (0, 0, 0, 0);
        using var turn = Turn();
        if (turn == null)
            return 1;
        try
        {
            ExcelSession? excel = null;
            try
            {
                foreach (var (name, skip) in books)
                {
                    var answerPath = Path.Combine(folder, PivotCorpus.FileName(name) + ".json");
                    if (!redo && File.Exists(answerPath))
                    {
                        there++;
                        continue;
                    }
                    var answer = new JsonObject { ["name"] = name };
                    if (skip != null)
                    {
                        answer["skipped"] = skip;
                        skipped++;
                        File.WriteAllText(answerPath, answer.ToJsonString(PivotFacts.Json) + "\n", new UTF8Encoding(false));
                        continue;
                    }
                    excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(3) };
                    var session = excel;
                    answer["excel"] = session.Version;
                    var place = Path.Combine(temp, Guid.NewGuid().ToString("N")[..8]);
                    Directory.CreateDirectory(place);
                    var copy = Path.Combine(place, Path.GetFileName(name));
                    File.Copy(Repo.File(name), copy, overwrite: true);
                    var result = Path.Combine(saved, name.Replace('/', Path.DirectorySeparatorChar));
                    result = Path.ChangeExtension(result, ".xlsx");
                    Directory.CreateDirectory(Path.GetDirectoryName(result)!);
                    try
                    {
                        if (File.Exists(result))
                            File.Delete(result);
                        var errors = session.Step(() => RefreshAll(session, copy, result, Repo.Password(name)));
                        if (errors.Count > 0)
                            answer["errors"] = new JsonArray(errors.Select(e => (JsonNode)e).ToArray());
                        answer["facts"] = JsonSerializer.SerializeToNode(PivotFacts.Read(File.ReadAllBytes(result), hashTexts: true), PivotFacts.Json);
                        asked++;
                    }
                    catch (Exception e) when (e is COMException or IOException or InvalidOperationException or TargetInvocationException
                                                  or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidDataException)
                    {
                        answer["error"] = Message(e);
                        failed++;
                        excel = Recover(session);
                    }
                    File.WriteAllText(answerPath, answer.ToJsonString(PivotFacts.Json) + "\n", new UTF8Encoding(false));
                    Console.WriteLine($"  {name}{(answer["error"] is { } error ? ": " + error : answer["errors"] is { } some ? ": " + some.ToJsonString() : "")}");
                }
            }
            finally
            {
                excel?.Dispose();
            }
        }
        finally
        {
            turn.Release();
            try { Directory.Delete(temp, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        Console.WriteLine($"pivottruth corpus: {books.Count} workbooks with pivot tables: {asked} refreshed by Excel, {skipped} skipped, {failed} failed, {there} answered before");
        return failed == 0 ? 0 : 1;
    }

    /// <summary>
    /// Opens a workbook, refreshes each of its pivot caches and saves it; the messages of the refreshes Excel refused.
    /// A cache Excel refreshed moves to the end of PivotCaches (measured), so the caches are taken before any refresh.
    /// </summary>
    static List<string> RefreshAll(ExcelSession excel, string path, string result, string? password)
    {
        var book = Busy(() => (object)excel.Open(path, password));
        var errors = new List<string>();
        try
        {
            if (Busy(() => Edits.Repaired((dynamic)book)) is { } caption)
                errors.Add("repaired: " + caption);
            var caches = Call(book, "PivotCaches")!;
            var count = (int)Get(caches, "Count")!;
            var all = new List<object?>();
            for (var i = 1; i <= count; i++)
                all.Add(Call(caches, "Item", i));
            for (var i = 1; i <= count; i++)
            {
                try
                {
                    Call(all[i - 1], "Refresh");
                    excel.WaitReady();
                }
                catch (Exception e) when (e is COMException or TargetInvocationException)
                {
                    errors.Add($"cache {i}: {Message(e)}");
                }
            }
            Busy(() => ExcelSession.Call(book, "SaveAs", [("Filename", Path.GetFullPath(result)), ("FileFormat", OpenXmlWorkbook)]));
        }
        finally
        {
            CloseBook(book);
        }
        return errors;
    }

    /// <summary>The engine's results opened by Excel: taken without repair, then refreshed; what Excel finds is kept beside them.</summary>
    static int Saved(List<string> filters, bool redo)
    {
        var folder = Path.Combine(Artifacts, "engine");
        if (!Directory.Exists(folder))
        {
            Console.WriteLine("pivottruth saved: no results of the engine yet (XlsxCheck pivot writes them)");
            return 0;
        }
        var files = Directory.GetFiles(folder, "*.xlsx", SearchOption.AllDirectories).Order(StringComparer.Ordinal)
            .Where(f => filters.Count == 0 || filters.Any(w => f.Contains(w, StringComparison.OrdinalIgnoreCase)))
            .Where(f => redo || !File.Exists(Path.ChangeExtension(f, ".excel.json")) || File.GetLastWriteTimeUtc(Path.ChangeExtension(f, ".excel.json")) < File.GetLastWriteTimeUtc(f))
            .ToList();
        var temp = Path.Combine(Path.GetTempPath(), "FreeSlate-pivot-" + Environment.ProcessId);
        var (opened, repaired, failed) = (0, 0, 0);
        using var turn = Turn();
        if (turn == null)
            return 1;
        try
        {
            ExcelSession? excel = null;
            try
            {
                foreach (var file in files)
                {
                    excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(3) };
                    var session = excel;
                    var answer = new JsonObject { ["excel"] = session.Version };
                    var place = Path.Combine(temp, Guid.NewGuid().ToString("N")[..8]);
                    Directory.CreateDirectory(place);
                    var copy = Path.Combine(place, Path.GetFileName(file));
                    File.Copy(file, copy, overwrite: true);
                    var result = Path.Combine(place, "refreshed.xlsx");
                    try
                    {
                        var errors = session.Step(() => RefreshAll(session, copy, result, null));
                        if (errors.Any(e => e.StartsWith("repaired", StringComparison.Ordinal)))
                            repaired++;
                        if (errors.Count > 0)
                            answer["errors"] = new JsonArray(errors.Select(e => (JsonNode)e).ToArray());
                        answer["facts"] = JsonSerializer.SerializeToNode(PivotFacts.Read(File.ReadAllBytes(result), hashTexts: false), PivotFacts.Json);
                        opened++;
                    }
                    catch (Exception e) when (e is COMException or IOException or InvalidOperationException or TargetInvocationException
                                                  or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidDataException)
                    {
                        answer["error"] = Message(e);
                        failed++;
                        excel = Recover(session);
                    }
                    File.WriteAllText(Path.ChangeExtension(file, ".excel.json"), answer.ToJsonString(PivotFacts.Json) + "\n", new UTF8Encoding(false));
                }
            }
            finally
            {
                excel?.Dispose();
            }
        }
        finally
        {
            turn.Release();
            try { Directory.Delete(temp, recursive: true); } catch (IOException) { } catch (UnauthorizedAccessException) { }
        }
        Console.WriteLine($"pivottruth saved: {files.Count} results of the engine: {opened} opened and refreshed by Excel ({repaired} repaired), {failed} failed");
        return failed + repaired == 0 ? 0 : 1;
    }
}
