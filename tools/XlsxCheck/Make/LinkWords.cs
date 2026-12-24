using System.Globalization;
using System.IO.Compression;
using System.Runtime.CompilerServices;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Make;

/// <summary>
/// Words for links to other workbooks (script 24-links): <c>other Rates.xlsx "One!A1=10" "Total:=One!$A$1:$A$3"</c>
/// makes another workbook with values and names, or changes the one there is (a file for Excel, a workbook that is given
/// when it is asked for by its path to the engine), <c>refer A1 "='{}[Rates.xlsx]One'!A1"</c> types a formula with the
/// folder of these files in the place of the braces, <c>refer-name</c> gives a name one, <c>change-link</c>, <c>update-link</c>
/// and <c>break-link</c> are Excel's commands, <c>sources A10</c> writes down the files the workbook is linked to.
/// </summary>
public sealed class LinkWords : MakeWords
{
    static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

    // ---------------------------------------------------------------- the engine

    const string Nowhere = "C:\\Reports\\";

    readonly ConditionalWeakTable<Workbook, Dictionary<string, Workbook>> others = [];

    public override bool Engine(Workbook book, Worksheet sheet, MakeLine line)
    {
        switch (line.Op)
        {
            case "other":
                {
                    var files = Files(book);
                    files.TryGetValue(Nowhere + line[0], out var other);
                    files[Nowhere + line[0]] = Fill(other, line);
                    return true;
                }
            case "refer":
                {
                    Files(book);
                    var cell = CellRef.Parse(line[0]);
                    var culture = book.Culture;
                    book.Culture = Culture.EnUS;
                    sheet.Enter(cell.Row, cell.Column, line[1].Replace("{}", Nowhere));
                    book.Culture = culture;
                    break;
                }
            case "refer-array":
                Files(book);
                sheet.SetArrayFormula(line[0], line[1].Replace("{}", Nowhere));
                break;
            case "refer-name":
                Files(book);
                book.Names.Set(line[0], line[1].Replace("{}", Nowhere));
                break;
            case "change-link":
                book.ChangeLink(Nowhere + line[0], Nowhere + line[1]);
                break;
            case "update-link":
                book.UpdateLink(Nowhere + line[0]);
                break;
            case "break-link":
                book.BreakLink(Nowhere + line[0]);
                break;
            case "sources":
                sheet[line[0]] = string.Join(", ", book.LinkSources.Select(s => s.Path[(s.Path.LastIndexOf('\\') + 1)..]));
                break;
            default:
                return false;
        }
        if (book.CalculationMode != CalculationMode.Manual)
            book.Recalculate();
        return true;
    }

    /// <summary>Excel saves the workbook into another folder than the others lie in, on the same drive.</summary>
    public override void Finish(Workbook book)
    {
        if (others.TryGetValue(book, out _))
            book.FileName = "C:\\Made\\Book.xlsx";
    }

    Dictionary<string, Workbook> Files(Workbook book)
    {
        if (!others.TryGetValue(book, out var files))
        {
            others.Add(book, files = new(StringComparer.OrdinalIgnoreCase));
            book.LinkOpener = files.GetValueOrDefault;
        }
        return files;
    }

    static Workbook Fill(Workbook? other, MakeLine line)
    {
        foreach (var word in line.Words.Skip(1))
        {
            var at = word.IndexOf('=', StringComparison.Ordinal);
            if (word[at - 1] == ':')
            {
                other!.Names.Set(word[..(at - 1)], word[(at + 1)..]);
                continue;
            }
            var (place, value) = (word[..at], word[(at + 1)..]);
            var (name, cell) = (place[..place.LastIndexOf('!')], place[(place.LastIndexOf('!') + 1)..]);
            other ??= Workbook.Create(name);
            var sheet = other.Sheet(name) ?? other.AddSheet(name);
            if (cell.Length == 0)
                continue;
            if (value.StartsWith('='))
                sheet.SetFormula(cell, value);
            else
                sheet[cell] = double.TryParse(value, NumberStyles.Float, Invariant, out var number) ? number : value is "TRUE" or "FALSE" ? value == "TRUE" : value;
        }
        other!.Calculate();
        return other;
    }

    // ---------------------------------------------------------------- Excel

    static readonly string Folder = Path.Combine(Path.GetTempPath(), "freeslate-links-" + Environment.ProcessId.ToString(Invariant)) + "\\";

    static LinkWords() => AppDomain.CurrentDomain.ProcessExit += (_, _) =>
    {
        try
        {
            if (Directory.Exists(Folder))
                Directory.Delete(Folder, true);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { }
    };

    readonly Dictionary<string, Workbook> written = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The workbook of the block that is being asked: each begins with no other workbook.</summary>
    readonly WeakReference asked = new(null);

    public override bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line)
    {
        if (line.Op is "other" or "refer" or "refer-name" && !ReferenceEquals(asked.Target, (object)book))
        {
            asked.Target = (object)book;
            // The checks' Excel does not calculate before it saves (see CalcWords): here each block says so itself.
            app.CalculateBeforeSave = true;
            written.Clear();
            Directory.CreateDirectory(Folder);
            foreach (var file in Directory.GetFiles(Folder))
                File.Delete(file);
        }
        const int Workbooks = 1;
        switch (line.Op)
        {
            case "other":
                written.TryGetValue(line[0], out var other);
                written[line[0]] = other = Fill(other, line);
                other.Save(Folder + line[0]);
                return true;
            case "refer":
                sheet.Range[line[0]].Formula = line[1].Replace("{}", Folder);
                return true;
            case "refer-array":
                sheet.Range[line[0]].FormulaArray = line[1].Replace("{}", Folder);
                return true;
            case "refer-name":
                book.Names.Add(line[0], line[1].Replace("{}", Folder));
                return true;
            case "change-link":
                book.ChangeLink(Folder + line[0], Folder + line[1], Workbooks);
                return true;
            case "update-link":
                book.UpdateLink(Folder + line[0], Workbooks);
                return true;
            case "break-link":
                book.BreakLink(Folder + line[0], Workbooks);
                return true;
            case "sources":
                {
                    var sources = book.LinkSources(Workbooks) as Array;
                    sheet.Range[line[0]].Value2 = string.Join(", ", sources?.Cast<object>().Select(s => Path.GetFileName((string)s)) ?? []);
                    return true;
                }
            default:
                return false;
        }
    }

    // ---------------------------------------------------------------- what a file says

    public override IEnumerable<string> Facts(ZipArchive file)
    {
        if (Read(file, "xl/workbook.xml") is not { } book || Read(file, "xl/_rels/workbook.xml.rels") is not { } relationships)
            yield break;
        // What the functions with values from outside ask for, and the cells that show it.
        foreach (var topic in Read(file, "xl/volatileDependencies.xml")?.Descendants().Where(e => e.Name.LocalName == "tp") ?? [])
        {
            var asked = string.Join(", ", topic.Elements().Where(e => e.Name.LocalName == "stp").Select(e => e.Value));
            yield return $"{Said(topic.Parent!.Parent!)} {Said(topic.Parent!)}: {asked} = {Said(topic)} {topic.Elements().First(e => e.Name.LocalName == "v").Value} in "
                         + string.Join(", ", topic.Elements().Where(e => e.Name.LocalName == "tr").Select(Said).Order(StringComparer.Ordinal));
        }
        var number = 0;
        foreach (var reference in book.Elements().Where(e => e.Name.LocalName == "externalReferences").Elements())
        {
            number++;
            var id = reference.Attributes().First(a => a.Name.LocalName == "id").Value;
            var part = relationships.Elements().First(r => (string?)r.Attribute("Id") == id).Attribute("Target")!.Value;
            part = part.StartsWith('/') ? part[1..] : "xl/" + part;
            var root = Read(file, part)!;
            if (root.Elements().First() is { Name.LocalName: "ddeLink" or "oleLink" } other)
            {
                yield return $"link {number}: {Said(other)}";
                foreach (var item in other.Descendants().Where(e => e.Name.LocalName is "ddeItem" or "oleItem"))
                {
                    var values = item.Elements().FirstOrDefault(e => e.Name.LocalName == "values");
                    yield return $"link {number}: {Said(item)}{(values == null ? "" : " " + Said(values) + " " + string.Join(" ", values.Elements().Select(v => $"{(string?)v.Attribute("t")}:{v.Value}")))}";
                }
                continue;
            }
            var targets = Read(file, part.Insert(part.LastIndexOf('/') + 1, "_rels/") + ".rels")!.Elements().ToDictionary(r => (string)r.Attribute("Id")!, r => ((string)r.Attribute("Target")!, (string)r.Attribute("Type")!));
            var link = root.Elements().First();
            var ways = link.DescendantsAndSelf().Where(e => e.Name.LocalName is "externalBook" or "absoluteUrl" or "relativeUrl").Select(e =>
            {
                var (target, type) = targets[e.Attributes().First(a => a.Name.LocalName == "id").Value];
                return $"{(e.Name.LocalName == "externalBook" ? type[(type.LastIndexOf('/') + 1)..] : e.Name.LocalName)} {(target.StartsWith("file:///", StringComparison.Ordinal) ? "file:///…" : "")}{target[(target.LastIndexOfAny(['\\', '/']) + 1)..]}";
            });
            yield return $"link {number}: {string.Join(", ", ways)}";
            var sheets = link.Descendants().Where(e => e.Name.LocalName == "sheetName").Select(e => (string)e.Attribute("val")!).ToList();
            // For a name Excel adds the file's own name to its sheets, which nothing uses.
            var used = link.Descendants().Where(e => e.Name.LocalName == "sheetData").ToDictionary(e => (int)e.Attribute("sheetId")!);
            yield return $"link {number} sheets: {string.Join(", ", sheets.Where((s, i) => !(used.TryGetValue(i, out var data) && data.Attribute("refreshError") != null && targets.Values.Any(t => t.Item1.EndsWith(s + ".xlsx", StringComparison.OrdinalIgnoreCase)))))}";
            foreach (var name in link.Descendants().Where(e => e.Name.LocalName == "definedName"))
                yield return $"link {number} name {(string?)name.Attribute("name")} {((string?)name.Attribute("refersTo"))?.Replace("#BEZUG!", "#REF!", StringComparison.Ordinal)} {(string?)name.Attribute("sheetId")}".TrimEnd();
            foreach (var cell in link.Descendants().Where(e => e.Name.LocalName == "cell"))
                yield return $"link {number} keeps {sheets[(int)cell.Ancestors().First(a => a.Name.LocalName == "sheetData").Attribute("sheetId")!]}!{(string?)cell.Attribute("r")} {(string?)cell.Attribute("t") ?? "n"} {cell.Value}";
            foreach (var (sheet, data) in used.Where(u => u.Value.Attribute("refreshError") != null && !targets.Values.Any(t => t.Item1.EndsWith(sheets[u.Key] + ".xlsx", StringComparison.OrdinalIgnoreCase))))
                yield return $"link {number} misses {sheets[sheet]}";
        }
    }

    /// <summary>An element by its name and attributes.</summary>
    static string Said(XElement element) => element.Name.LocalName + string.Concat(element.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => $" {a.Name.LocalName}={a.Value}"));

    static XElement? Read(ZipArchive file, string part)
    {
        if (file.GetEntry(part) is not { } entry)
            return null;
        using var stream = entry.Open();
        return XDocument.Load(stream).Root;
    }
}
