using System.Globalization;
using System.IO.Compression;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Pivot;
using FreeSlate.Xlsx.Sorting;

namespace XlsxCheck.Checks;

// XlsxCheck pivot api: the scripts Excel played are played through the engine's own interface, and the workbooks held
// against each other: the cells, and the markup of tables and caches line by line.
public static partial class PivotCheck
{
    static int Api(List<string> filters, bool verbose)
    {
        Console.WriteLine("pivot api: the engine plays the scripts Excel played");
        var tally = new Tally();
        var folder = Path.Combine(Results, "api");
        Directory.CreateDirectory(folder);
        var (definitions, caches, refusals) = (0, 0, 0);
        foreach (var script in PivotScript.All(filters))
        {
            var answer = Path.ChangeExtension(script.Path, ".json");
            var made = Path.Combine(Repo.Artifacts, "pivot", "own", script.Name + ".xlsx");
            if (!File.Exists(answer) || !File.Exists(made))
                continue;
            var node = JsonNode.Parse(File.ReadAllText(answer))!;
            if (node["facts"] is not { } facts || node["error"] != null)
                continue;
            var refused = (string?)node["refused"];
            var excel = File.ReadAllBytes(made);
            byte[] engine;
            string? own = null;
            try
            {
                using var book = PivotData.All[script.Data]();
                book.Culture = Culture.DeDE;
                var player = new ApiPlayer(book);
                foreach (var step in script.Steps)
                {
                    try
                    {
                        player.Do(step);
                    }
                    catch (Exception e) when (refused != null && refused.StartsWith($"line {step.Line} ", StringComparison.Ordinal)
                        && e is InvalidOperationException or ArgumentException or FormatException)
                    {
                        own = e.Message;
                        break;
                    }
                }
                book.Calculate();
                engine = book.ToArray();
            }
            catch (Exception e) when (e is not OutOfMemoryException)
            {
                tally.Books++;
                tally.Failed++;
                Console.WriteLine($"  {script.Name}: {e.GetType().Name}: {e.Message}");
                if (verbose)
                    Console.WriteLine(e.StackTrace);
                continue;
            }
            if (refused != null && own == null)
                Console.WriteLine($"  {script.Name}: Excel refused {refused}");
            else if (refused != null)
                refusals++;
            Keep(Path.Combine(folder, script.Name + ".xlsx"), engine);
            Hold(script.Name, engine, PivotFacts.Read(engine, hashTexts: false), excel, facts.Deserialize<PivotFacts>(PivotFacts.Json)!, tally, verbose);
            if (facts.Deserialize<PivotFacts>(PivotFacts.Json)!.Answers is { } answers)
                Answers(script, PivotFacts.Read(engine, hashTexts: false), answers);
            var (mine, theirs) = (Markups(engine), Markups(excel));
            foreach (var (name, table) in theirs)
            {
                if (!mine.TryGetValue(name, out var have))
                    continue;
                definitions += Lines(script.Name, name + " definition", have.Table, table.Table, verbose) ? 1 : 0;
                caches += Lines(script.Name, name + " cache", have.Cache, table.Cache, verbose) ? 1 : 0;
            }
        }
        tally.Print("own");
        Console.WriteLine($"    {definitions} definitions and {caches} caches with Excel's markup; {refusals} refusals as Excel's");
        return tally.Failed;
    }

    /// <summary>Compares two lists of lines and shows what differs first.</summary>
    static bool Lines(string script, string what, List<string> have, List<string> want, bool verbose)
    {
        if (have.SequenceEqual(want))
            return true;
        var shown = 0;
        for (var i = 0; i < Math.Max(have.Count, want.Count) && shown < (verbose ? 40 : 1); i++)
        {
            var (a, b) = (i < have.Count ? have[i] : "-", i < want.Count ? want[i] : "-");
            if (a == b)
                continue;
            shown++;
            var at = 0;
            while (at < a.Length && at < b.Length && a[at] == b[at])
                at++;
            at = Math.Max(0, at - 40);
            var length = verbose ? 400 : 110;
            Console.WriteLine($"  {script} {what} {i}: {a.Substring(at, Math.Min(length, a.Length - at))}  /  {b.Substring(at, Math.Min(length, b.Length - at))}");
        }
        return false;
    }

    static readonly XNamespace Rels = "http://schemas.openxmlformats.org/package/2006/relationships";

    /// <summary>The markup of each pivot table and of its cache as lines, without what differs from one saving to the next.</summary>
    static Dictionary<string, (List<string> Table, List<string> Cache)> Markups(byte[] file)
    {
        using var zip = new ZipArchive(new MemoryStream(file, false), ZipArchiveMode.Read);
        XElement Part(string name)
        {
            using var stream = zip.GetEntry(name.TrimStart('/'))!.Open();
            return XDocument.Load(stream).Root!;
        }
        // Number formats by their codes: their numbers and those of formats of cells are given anew with each saving.
        var codes = Part("xl/styles.xml").Descendants().Where(e => e.Name.LocalName == "numFmt").GroupBy(e => (string)e.Attribute("numFmtId")!).ToDictionary(g => g.Key, g => (string)g.First().Attribute("formatCode")!);
        XElement Formatted(XElement root)
        {
            foreach (var element in root.DescendantsAndSelf())
            {
                if (element.Attribute("numFmtId") is { } id && codes.TryGetValue(id.Value, out var code))
                    id.Value = code;
                element.SetAttributeValue("dxfId", null);
            }
            return root;
        }
        string? Target(string part, string type)
        {
            var folder = part[..(part.LastIndexOf('/') + 1)];
            var rels = folder + "_rels/" + part[folder.Length..] + ".rels";
            if (zip.GetEntry(rels) == null)
                return null;
            var target = (string?)Part(rels).Elements(Rels + "Relationship").FirstOrDefault(r => ((string?)r.Attribute("Type"))!.EndsWith("/" + type, StringComparison.Ordinal))?.Attribute("Target");
            return target == null ? null : new Uri(new Uri("http://x/" + folder), target).AbsolutePath.TrimStart('/');
        }
        var all = new Dictionary<string, (List<string>, List<string>)>();
        // By the sheets' places and the tables' names: the parts are numbered anew with each saving.
        foreach (var (name, sheet) in Sheets(zip))
        {
            var table = Part(name);
            var cachePart = Target(name, "pivotCacheDefinition")!;
            var cache = Canonical(Formatted(Part(cachePart)));
            if (Target(cachePart, "pivotCacheRecords") is { } records)
                cache.AddRange(Canonical(Part(records)));
            all[$"{sheet} {(string)table.Attribute("name")!}"] = (Canonical(Formatted(table)), cache);
        }
        return all;
    }

    /// <summary>The pivot tables' parts of a package with the numbers of their sheets.</summary>
    static IEnumerable<(string Part, int Sheet)> Sheets(ZipArchive zip)
    {
        XElement? Read(string name)
        {
            if (zip.GetEntry(name) is not { } entry)
                return null;
            using var stream = entry.Open();
            return XDocument.Load(stream).Root!;
        }
        string Absolute(string folder, string target) => new Uri(new Uri("http://x/" + folder), target).AbsolutePath.TrimStart('/');
        var targets = Read("xl/_rels/workbook.xml.rels")!.Elements(Rels + "Relationship").ToDictionary(r => (string)r.Attribute("Id")!, r => Absolute("xl/", (string)r.Attribute("Target")!));
        var number = 0;
        foreach (var sheet in Read("xl/workbook.xml")!.Descendants().Where(e => e.Name.LocalName == "sheet"))
        {
            number++;
            if (sheet.Attributes().FirstOrDefault(a => a.Name.LocalName == "id")?.Value is not { } id || !targets.TryGetValue(id, out var part))
                continue;
            var folder = part[..(part.LastIndexOf('/') + 1)];
            foreach (var relationship in Read(folder + "_rels/" + part[folder.Length..] + ".rels")?.Elements(Rels + "Relationship") ?? [])
            {
                if (((string)relationship.Attribute("Type")!).EndsWith("/pivotTable", StringComparison.Ordinal))
                    yield return (Absolute(folder, (string)relationship.Attribute("Target")!), number);
            }
        }
    }

    static readonly HashSet<string> Defaults =
    [
        "pivotCacheDefinition saveData 1", "pivotTableDefinition outline 0", "pivotTableDefinition outlineData 0", "pivotField outline 1", "* compact 1", "* compactData 1", "* useAutoFormatting 0", "* dataOnRows 0", "* showDrill 1", "dataField subtotal sum", "* numFmtId General", "* numFmtId 0", "pivotCacheDefinition optimizeMemory 0", "pivotCacheDefinition backgroundQuery 0", "* t data", "* s 0", "* h 0",
    ];

    static List<string> Canonical(XElement root)
    {
        // Extensions of newer versions that say nothing about the table: numbers for slicers, defaults of new fields, sources without connections.
        string[] aside = ["{F4336242-56EE-4DD3-A5F7-E900642BF6E9}", "{725AE2AE-9491-48be-B2B4-4EB974FC3084}", "{9F748A41-CAEA-4470-BF7A-CE61E8FFA7F9}", "{747A6164-185A-40DC-8AA5-F01512510D54}"];
        root.Descendants().Where(e => e.Name.LocalName == "ext" && aside.Contains((string?)e.Attribute("uri"), StringComparer.OrdinalIgnoreCase)).Remove();
        root.Descendants().Where(e => e.Name.LocalName == "extLst" && !e.HasElements).Remove();
        var lines = new List<string> { Attributes(root) };
        foreach (var child in root.Elements())
        {
            if (child.Name.LocalName is "pivotFields" or "cacheFields" or "dataFields" or "filters")
            {
                lines.Add(child.Name.LocalName + Attributes(child));
                lines.AddRange(child.Elements().Select(One));
            }
            else
                lines.Add(One(child));
        }
        return lines;

        // What says nothing: numbers given anew with each saving, and values that are the default ones.
        static string Attributes(XElement element) => string.Concat(element.Attributes()
            .Where(a => !a.IsNamespaceDeclaration && a.Name.LocalName is not ("uid" or "Ignorable" or "refreshedBy" or "refreshedDate" or "cacheId" or "id" or "pivotCacheId")
                && !Defaults.Contains($"{element.Name.LocalName} {a.Name.LocalName} {a.Value}") && !Defaults.Contains($"* {a.Name.LocalName} {a.Value}"))
            .OrderBy(a => a.Name.LocalName, StringComparer.Ordinal).Select(a => $" {a.Name.LocalName}=\"{Value(a.Value)}\""));
        // Excel writes numbers with 17 digits, the engine with as many as they need.
        static string Value(string text) => text.Contains('.') && double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number.ToString("R", CultureInfo.InvariantCulture) : text;
        static string One(XElement element) => $"<{element.Name.LocalName}{Attributes(element)}>{string.Concat(element.Elements().Where(e => e.Name.LocalName != "pivotCacheDefinition").Select(One))}</>";
    }

    /// <summary>Plays the lines of a script through the engine's interface, as <see cref="Excel.PivotTruth"/> plays them in Excel.</summary>
    internal sealed class ApiPlayer(Workbook book)
    {
        PivotTable? table;
        PivotCache? cache;
        string source = "";
        Worksheet? asked;
        int tables, questions;
        readonly List<PivotRange> consolidated = [];

        internal PivotTable Table => table ?? throw new FormatException("no pivot table made yet");

        PivotField Field(string name) => Table.Field(name) ?? throw new ArgumentException("no field " + name);

        PivotItem Item(string field, string name) => Field(field).Item(name) ?? throw new ArgumentException($"no item {name} of {field}");

        /// <summary>A range as Excel's object model is given it, "Data!R1C1:R13C6", in the other notation.</summary>
        static string OfR1C1(string source) => System.Text.RegularExpressions.Regex.Replace(source, @"R(\d+)C(\d+)",
            m => CellRef.ColumnName(int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture) - 1) + m.Groups[1].Value);

        PivotDataField Data(string name) => Table.DataField(name) ?? throw new ArgumentException("no data field " + name);

        (Worksheet Sheet, string Range) Range(string text)
        {
            var bang = text.LastIndexOf('!');
            return (book.Sheet(text[..bang].Trim('\''))!, text[(bang + 1)..].Replace("$", "", StringComparison.Ordinal));
        }

        public void Do(PivotStep step)
        {
            switch (step.Verb)
            {
                case "source":
                    source = step.Arg(0) is "table" or "name" ? step.Arg(1) : step.Arg(0);
                    cache = null;
                    break;
                case "consolidate":
                    consolidated.Add(new PivotRange(step.Arg(0), [.. step.Args[1..]]));
                    break;
                case "table" when step.Args.Length >= 2:
                    {
                        var (sheet, range) = Range(step.Arg(1));
                        sheet.AddTable(range, step.Arg(0));
                        break;
                    }
                case "name":
                    book.Names.Set(step.Arg(0), step.Arg(1));
                    break;
                case "place":
                    {
                        var bang = step.Arg(0).LastIndexOf('!');
                        var name = step.Arg(0)[..bang].Trim('\'');
                        var sheet = book.Sheet(name);
                        if (sheet == null)
                        {
                            sheet = book.AddSheet(after: book.Sheets[^1]);
                            sheet.Name = name;
                        }
                        tables++;
                        var own = step.Args.Length > 1 ? step.Arg(1) : "PivotTable" + tables.ToString(CultureInfo.InvariantCulture);
                        var cell = step.Arg(0)[(bang + 1)..];
                        table = consolidated.Count > 0 ? sheet.AddPivotTable(cell, consolidated, own) : cache == null ? sheet.AddPivotTable(cell, source, own) : sheet.AddPivotTable(cell, cache, own);
                        cache = table.Cache;
                        consolidated.Clear();
                        if (cache.SourceKind == PivotSourceKind.Consolidation)
                            break;
                        // Excel's object model makes tables without what its window sets for new ones.
                        table.Root.SetAttributeValue("outline", null);
                        table.Root.SetAttributeValue("outlineData", null);
                        table.Write();
                        break;
                    }
                case "row":
                    Table.AddRowField(step.Arg(0));
                    break;
                case "column":
                    Table.AddColumnField(step.Arg(0));
                    break;
                case "page":
                    Table.AddPageField(step.Arg(0)).Position = 1;
                    break;
                case "value":
                    {
                        // Excel's object model takes a field off its axis to summarize it.
                        var field = Field(step.Arg(0));
                        if (field.Orientation != PivotAxis.None)
                            field.Orientation = PivotAxis.None;
                        PivotFunction? function = step.Args.Length < 2 ? PivotFunction.Sum : step.Arg(1) == "auto" ? null : Function(step.Arg(1));
                        Table.AddDataField(step.Arg(0), function, step.Args.Length > 2 ? step.Arg(2) : null);
                        break;
                    }
                case "layout":
                    Table.SetForm(Enum.Parse<PivotForm>(step.Arg(0), ignoreCase: true));
                    break;
                case "set":
                    Set(step);
                    break;
                case "hide":
                    Item(step.Arg(0), step.Arg(1)).Visible = false;
                    break;
                case "show":
                    Item(step.Arg(0), step.Arg(1)).Visible = true;
                    break;
                case "filter":
                    Field(step.Arg(0)).ChosenItem = step.Arg(1);
                    break;
                case "collapse":
                    Item(step.Arg(0), step.Arg(1)).ShowDetail = false;
                    break;
                case "sort":
                    Field(step.Arg(0)).Sort(step.Arg(1) == "descending" ? PivotSortOrder.Descending : PivotSortOrder.Ascending, step.Args.Length > 2 ? Data(step.Arg(2)) : null);
                    break;
                case "move":
                    Item(step.Arg(0), step.Arg(1)).Position = int.Parse(step.Arg(2), CultureInfo.InvariantCulture);
                    break;
                case "group":
                    Group(step);
                    break;
                case "ungroup":
                    Field(step.Arg(0)).Ungroup();
                    break;
                case "groupitems":
                    Field(step.Arg(0)).GroupItems(null, step.Args[1..]);
                    break;
                case "calcfield":
                    Table.AddCalculatedField(step.Arg(0), step.Arg(1));
                    break;
                case "calcitem":
                    Field(step.Arg(0)).AddCalculatedItem(step.Arg(1), step.Arg(2));
                    break;
                case "datapos":
                    Table.ValuesField.Orientation = step.Arg(0) == "rows" ? PivotAxis.Row : PivotAxis.Column;
                    if (step.Args.Length > 1)
                        Table.ValuesField.Position = int.Parse(step.Arg(1), CultureInfo.InvariantCulture);
                    break;
                case "refresh":
                    Table.Refresh();
                    break;
                case "do":
                    Call(step);
                    break;
                case "change":
                    {
                        var (sheet, range) = Range(step.Arg(0));
                        var cell = CellRef.Parse(range);
                        sheet.SetValue(cell.Row, cell.Column, Value(step.Arg(1)));
                        break;
                    }
                case "numberformat":
                    {
                        var (sheet, range) = Range(step.Arg(0));
                        var cells = RangeRef.Parse(range);
                        for (var r = cells.Row; r <= cells.LastRow; r++)
                        {
                            for (var c = cells.Column; c <= cells.LastColumn; c++)
                                sheet.SetNumberFormat(r, c, step.Arg(1));
                        }
                        break;
                    }
                case "pfilter":
                    Filter(step);
                    break;
                case "ask":
                    if (asked == null)
                    {
                        asked = book.AddSheet(after: book.Sheets[^1]);
                        asked.Name = PivotFacts.Questions;
                    }
                    asked.SetFormula(questions++, 0, step.Arg(0).TrimStart('='));
                    break;
                case "remove":
                    Field(step.Arg(0)).Orientation = PivotAxis.None;
                    break;
                case "removedata":
                    Data(step.Arg(0)).Remove();
                    break;
                default:
                    throw new FormatException($"line {step.Line}: no such verb: {step.Verb}");
            }
        }

        static CellValue Value(string word) => double.TryParse(word, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) ? number : word is "true" or "false" ? word == "true" : word;

        static PivotFunction Function(string name) => name.ToLowerInvariant() switch
        {
            "sum" => PivotFunction.Sum,
            "count" => PivotFunction.Count,
            "average" => PivotFunction.Average,
            "max" => PivotFunction.Max,
            "min" => PivotFunction.Min,
            "product" => PivotFunction.Product,
            "countnums" => PivotFunction.CountNumbers,
            "stddev" => PivotFunction.StdDev,
            "stddevp" => PivotFunction.StdDevP,
            "var" => PivotFunction.Var,
            "varp" => PivotFunction.VarP,
            _ => throw new FormatException("no such function: " + name),
        };

        void Group(PivotStep step)
        {
            var field = Field(step.Arg(0));
            if (step.Arg(1).StartsWith("days/", StringComparison.Ordinal))
                field.GroupDays(int.Parse(step.Arg(1)[5..], CultureInfo.InvariantCulture));
            else if (Enum.TryParse<PivotGroupBy>(step.Arg(1), ignoreCase: true, out _) && !char.IsAsciiDigit(step.Arg(1)[0]))
                field.GroupDates([.. step.Args[1..].Select(a => Enum.Parse<PivotGroupBy>(a, ignoreCase: true))]);
            else
            {
                static double? Bound(string text) => text == "auto" ? null : double.Parse(text, CultureInfo.InvariantCulture);
                field.GroupNumbers(double.Parse(step.Arg(3), CultureInfo.InvariantCulture), Bound(step.Arg(1)), Bound(step.Arg(2)));
            }
        }

        void Filter(PivotStep step)
        {
            var field = Field(step.Arg(0));
            var type = step.Arg(1)[2..];
            double Number(int at) => double.Parse(step.Arg(at), CultureInfo.InvariantCulture);
            DateTime Date(int at) => DateTime.Parse(step.Arg(at), CultureInfo.InvariantCulture);
            if (type.StartsWith("Top", StringComparison.Ordinal) || type.StartsWith("Bottom", StringComparison.Ordinal))
            {
                var by = type.EndsWith("Count", StringComparison.Ordinal) ? PivotTopFilter.Items : type.EndsWith("Percent", StringComparison.Ordinal) ? PivotTopFilter.Percent : PivotTopFilter.Sum;
                field.FilterTop(Data(step.Args[^1]), Number(2), by, type.StartsWith("Bottom", StringComparison.Ordinal));
                return;
            }
            static string Condition(string name) => name switch
            {
                "Equals" => "Equal",
                "DoesNotEqual" => "NotEqual",
                "DoesNotBeginWith" => "NotBeginsWith",
                "DoesNotEndWith" => "NotEndsWith",
                "DoesNotContain" => "NotContains",
                "IsGreaterThan" => "GreaterThan",
                "IsGreaterThanOrEqualTo" => "GreaterThanOrEqual",
                "IsLessThan" => "LessThan",
                "IsLessThanOrEqualTo" => "LessThanOrEqual",
                "IsBetween" => "Between",
                "IsNotBetween" => "NotBetween",
                _ => name,
            };
            if (type.StartsWith("Caption", StringComparison.Ordinal))
                field.FilterLabels(Enum.Parse<PivotLabelFilter>(Condition(type[7..])), step.Arg(2), step.Args.Length > 3 ? step.Arg(3) : null);
            else if (type.StartsWith("Value", StringComparison.Ordinal))
                field.FilterValues(Data(step.Args[^1]), Enum.Parse<PivotValueFilter>(Condition(type[5..])), Number(2), step.Args.Length > 4 ? Number(3) : null);
            else if (type.StartsWith("AllDatesInPeriod", StringComparison.Ordinal))
                field.FilterDates(Enum.Parse<DynamicFilter>(type[16..]));
            else
                field.FilterDates(type switch
                {
                    "SpecificDate" => PivotDateFilter.Equal,
                    "NotSpecificDate" => PivotDateFilter.NotEqual,
                    "Before" => PivotDateFilter.Before,
                    "BeforeOrEqualTo" => PivotDateFilter.BeforeOrEqual,
                    "After" => PivotDateFilter.After,
                    "AfterOrEqualTo" => PivotDateFilter.AfterOrEqual,
                    "DateBetween" => PivotDateFilter.Between,
                    "DateNotBetween" => PivotDateFilter.NotBetween,
                    _ => throw new FormatException(step.Text),
                }, Date(2), step.Args.Length > 3 ? Date(3) : null);
        }

        readonly Dictionary<string, (PivotShowAs Kind, string Field, string Item)> shown = [];

        void Set(PivotStep step)
        {
            var target = step.Arg(0);
            var rest = target is "table" or "values" or "cache" ? step.Args[1..] : target is "item" ? step.Args[3..] : step.Args[2..];
            var (property, value) = (rest[0], rest[1]);
            var on = value == "true";
            switch (target)
            {
                case "table":
                    switch (property)
                    {
                        case "RowGrand": Table.RowGrandTotals = on; break;
                        case "ColumnGrand": Table.ColumnGrandTotals = on; break;
                        case "CompactLayoutRowHeader": Table.RowHeaderCaption = value; break;
                        case "CompactLayoutColumnHeader": Table.ColumnHeaderCaption = value; break;
                        case "CompactRowIndent": Table.CompactRowIndent = int.Parse(value, CultureInfo.InvariantCulture); break;
                        case "GrandTotalName": Table.GrandTotalCaption = value; break;
                        case "ErrorString": Table.ErrorCaption = value; break;
                        case "DisplayErrorString": Table.ShowErrorCaption = on; break;
                        case "NullString": Table.MissingCaption = value; break;
                        case "DisplayNullString": Table.ShowMissingCaption = on; break;
                        case "HasAutoFormat": Table.AutoFit = on; break;
                        case "PreserveFormatting": Table.PreserveFormatting = on; break;
                        case "DisplayFieldCaptions": Table.ShowHeaders = on; break;
                        case "MergeLabels": Table.MergeLabels = on; break;
                        case "ShowDrillIndicators": Table.ShowButtons = on; break;
                        case "PageFieldWrapCount": Table.FiltersPerLine = int.Parse(value, CultureInfo.InvariantCulture); break;
                        case "PageFieldOrder": Table.FiltersAcross = value == "2"; break;
                        case "InGridDropZones": Table.ClassicLayout = on; break;
                        case "ShowValuesRow": Table.ShowValuesRow = on; break;
                        case "SortUsingCustomLists": Table.SortUsingCustomLists = on; break;
                        case "AllowMultipleFilters": Table.AllowMultipleFilters = on; break;
                        case "RepeatItemsOnEachPrintedPage": Table.RepeatItemsOnPrintedPages = on; break;
                        case "PrintTitles": Table.PrintTitles = on; break;
                        case "PrintDrillIndicators": Table.PrintButtons = on; break;
                        case "AlternativeText": Table.AltText = value; break;
                        case "Summary": Table.AltTextSummary = value; break;
                        case "Tag": Table.Tag = value; break;
                        case "PageFieldStyle": Table.FilterStyle = value; break;
                        case "VacatedStyle": Table.VacatedStyle = value; break;
                        case "DisplayContextTooltips": Table.ShowTooltips = on; break;
                        case "FieldListSortAscending": Table.SortFieldList = on; break;
                        case "EnableDrilldown": Table.AllowDetails = on; break;
                        case "EnableFieldDialog": Table.AllowFieldSettings = on; break;
                        case "EnableFieldList": Table.AllowFieldList = on; break;
                        case "EnableWizard": Table.AllowWizard = on; break;
                        case "EnableDataValueEditing": Table.AllowValueEditing = on; break;
                        case "SaveData": Table.Cache.SaveData = on; break;
                        // What Excel reads into its own settings alone, and leaves no trace of in the file.
                        case "SmallGrid": break;
                        case "VisualTotals" when !on: break;
                        case "CacheIndex": Table.SetCache(book.PivotCaches[int.Parse(value, CultureInfo.InvariantCulture) - 1]); break;
                        case "Location": Table.MoveTo(value[(value.LastIndexOf('!') + 1)..]); break;
                        // Of cubes alone.
                        case "SubtotalHiddenPageItems" or "DisplayImmediateItems" or "DisplayMemberPropertyTooltips" or "TotalsAnnotation" or "VisualTotals" or "DisplayEmptyRow" or "DisplayEmptyColumn":
                            throw new InvalidOperationException("Only a table of a cube has " + property + ".");
                        case "TableStyle2": Table.StyleName = value == "" ? null : value; break;
                        default: throw new FormatException(step.Text);
                    }
                    break;
                case "field":
                    var field = Field(step.Arg(1));
                    switch (property)
                    {
                        case "Caption": field.Caption = value; break;
                        case "EnableMultiplePageItems": field.MultipleItems = on; break;
                        case "IncludeNewItemsInFilter": field.IncludeNewItems = on; break;
                        case "LayoutBlankLine": field.BlankLines = on; break;
                        case "LayoutCompactRow" when field.Form == PivotForm.Tabular: break;
                        case "LayoutCompactRow": field.Form = on ? PivotForm.Compact : PivotForm.Outline; break;
                        case "LayoutForm": field.Form = value is "xlOutline" or "1" ? field.Form == PivotForm.Tabular ? PivotForm.Outline : field.Form : PivotForm.Tabular; break;
                        case "LayoutPageBreak": field.PageBreaks = on; break;
                        case "SubtotalName": field.SubtotalCaption = value; break;
                        case "NumberFormat": field.NumberFormat = value; break;
                        case "EnableItemSelection": field.ShowFilterButton = on; break;
                        case "DragToRow": field.DragToRows = on; break;
                        case "DragToColumn": field.DragToColumns = on; break;
                        case "DragToPage": field.DragToFilters = on; break;
                        case "DragToData": field.DragToValues = on; break;
                        case "DragToHide": field.DragOff = on; break;
                        case "LayoutSubtotalLocation": field.SubtotalsAtTop = value != "bottom"; break;
                        case "Position": field.Position = int.Parse(value, CultureInfo.InvariantCulture); break;
                        case "RepeatLabels": field.RepeatLabels = on; break;
                        case "ShowAllItems": field.ShowAllItems = on; break;
                        case "Subtotals" when value is "none" or "off": field.AutomaticSubtotal = false; break;
                        case "Subtotals" when value == "automatic": field.AutomaticSubtotal = true; break;
                        case "Subtotals": field.Subtotals = [.. rest[1..].Select(Function)]; break;
                        default: throw new FormatException(step.Text);
                    }
                    break;
                case "item":
                    if (property == "ShowDetail")
                        Item(step.Arg(1), step.Arg(2)).ShowDetail = on;
                    else
                        Item(step.Arg(1), step.Arg(2)).Caption = value;
                    break;
                case "values":
                    Table.ValuesForm = PivotForm.Tabular;
                    break;
                case "cache":
                    switch (property)
                    {
                        case "RefreshOnFileOpen": Table.Cache.RefreshOnLoad = on; break;
                        case "MissingItemsLimit": Table.Cache.MissingItemsLimit = value == "-1" ? null : int.Parse(value, CultureInfo.InvariantCulture); break;
                        case "EnableRefresh": Table.Cache.AllowRefresh = on; break;
                        case "SaveData": Table.Cache.SaveData = on; break;
                        case "OptimizeCache": Table.Cache.OptimizeMemory = on; break;
                        case "SourceData": Table.Cache.SetSource(OfR1C1(value)); break;
                        default: throw new FormatException(step.Text);
                    }
                    break;
                default:
                    var data = Data(step.Arg(1));
                    switch (property)
                    {
                        case "Caption": data.Caption = value; break;
                        case "NumberFormat": data.NumberFormat = value; break;
                        case "Calculation" or "BaseField" or "BaseItem":
                            // Excel's object model takes them one by one; the interface takes them together.
                            (PivotShowAs Kind, string Field, string Item) known = shown.GetValueOrDefault(step.Arg(1), (PivotShowAs.Normal, "", ""));
                            known = property switch { "Calculation" => (Kind(value), known.Field, known.Item), "BaseField" => (known.Kind, value, known.Item), _ => (known.Kind, known.Field, value) };
                            shown[step.Arg(1)] = known;
                            var toItem = known.Kind is PivotShowAs.Difference or PivotShowAs.Percent or PivotShowAs.PercentDifference;
                            var along = known.Kind is PivotShowAs.RunningTotal or PivotShowAs.PercentOfRunningTotal or PivotShowAs.RankAscending or PivotShowAs.RankDescending or PivotShowAs.PercentOfParent;
                            if ((toItem || along) && known.Field == "" || toItem && known.Item == "")
                                break;
                            var based = known.Field == "" ? null : Field(known.Field);
                            if (toItem && known.Item == "(previous)")
                                data.ShowToPrevious(known.Kind, based!);
                            else if (toItem && known.Item == "(next)")
                                data.ShowToNext(known.Kind, based!);
                            else
                            {
                                if (toItem)
                                    data.Show(known.Kind, based!, known.Item);
                                else
                                    data.Show(known.Kind, based);
                            }
                            break;
                        default: throw new FormatException(step.Text);
                    }
                    break;
            }
        }

        /// <summary>A method of the table or of a field, by the name Excel's object model has for it.</summary>
        void Call(PivotStep step)
        {
            var (target, rest) = step.Arg(0) == "field" ? (Field(step.Arg(1)), step.Args[2..]) : ((PivotField?)null, step.Args[1..]);
            string? Given(int at) => rest.Length > at && rest[at] != "missing" ? rest[at] : null;
            switch (rest[0])
            {
                case "ClearTable": Table.Clear(); break;
                case "ClearAllFilters" when target == null: Table.ClearFilters(); break;
                case "ClearAllFilters": target!.ClearFilters(); break;
                case "ClearLabelFilters": target!.ClearLabelFilters(); break;
                case "ClearValueFilters": target!.ClearValueFilters(); break;
                case "ClearManualFilter": target!.ShowHiddenItems(); break;
                case "RepeatAllLabels": Table.RepeatLabels(rest[1] is "2" or "repeat"); break;
                case "SubtotalLocation": Table.PlaceSubtotals(rest[1] is "1" or "top"); break;
                case "ShowPages": Table.ShowFilterPages(rest[1]); break;
                case "ListFormulas": Table.ListFormulas(); break;
                case "ChangePivotCache": Table.SetSource(rest[1]); break;
                case "PivotTableWizard": Table.SetSource(OfR1C1(rest[2])); break;
                case "AddFields": Table.PlaceFields(Given(1)?.Split(','), Given(2)?.Split(','), Given(3)?.Split(','), Given(4) == "true"); break;
                default: throw new FormatException(step.Text);
            }
        }

        static PivotShowAs Kind(string name) => name switch
        {
            "difference" => PivotShowAs.Difference,
            "index" => PivotShowAs.Index,
            "percent" => PivotShowAs.Percent,
            "percentDiff" => PivotShowAs.PercentDifference,
            "percentOfCol" => PivotShowAs.PercentOfColumn,
            "percentOfParent" => PivotShowAs.PercentOfParent,
            "percentOfParentCol" => PivotShowAs.PercentOfParentColumn,
            "percentOfParentRow" => PivotShowAs.PercentOfParentRow,
            "percentOfRow" => PivotShowAs.PercentOfRow,
            "percentOfRunningTotal" => PivotShowAs.PercentOfRunningTotal,
            "percentOfTotal" => PivotShowAs.PercentOfTotal,
            "rankAscending" => PivotShowAs.RankAscending,
            "rankDescending" => PivotShowAs.RankDescending,
            "runTotal" => PivotShowAs.RunningTotal,
            _ => throw new FormatException("no such calculation: " + name),
        };
    }
}
