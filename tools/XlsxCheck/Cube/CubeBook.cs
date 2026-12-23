using System.Security.Cryptography;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Model;
using XlsxCheck.Dax;

namespace XlsxCheck.Cube;

/// <summary>
/// A model for questions about cube functions, MDX and pivot tables (tests/corpus/xlsx/questions/cube/models/*.txt): one of those the questions in
/// DAX have, and what those cannot say, because Excel's object model cannot make it:
/// <code>
/// base star                                       the model of questions/dax/models/star.txt
/// column Sales[Net] = Sales[Amount]*2             a calculated column
/// sort Dates[Month] by MonthNo                    a column sorted by another
/// hierarchy Dates[Calendar] = Year, Month, Date as Day
/// format Sales[Total] = #,0.00                    of a measure or a column
/// hide Products[ProductKey]                       a column, a measure, a table ("hide Budget")
/// dates Dates[Date]                               the table is one of dates
/// measure Sales[Net total] = SUM(Sales[Net])
/// implicit Sales[Sum of Qty] = SUM('Sales'[Qty])  a measure as Excel makes it for the values of a pivot table
/// kpi Sales[Total] = target | state | picture | trend | picture
/// </code>
/// The engine writes it into a workbook, which Excel opens and answers from.
/// </summary>
public sealed class CubeBook
{
    public string Name { get; private init; } = "";

    /// <summary>A sign of what the model is, by which kept answers know that they belong to it.</summary>
    public string Hash { get; private init; } = "";

    DaxBook of = null!;
    readonly List<(string Word, string What)> steps = [];

    public static string Folder => Path.Combine(Repo.Corpus, "questions", "cube", "models");

    public static CubeBook Read(string name)
    {
        var lines = File.ReadAllLines(Path.Combine(Folder, name + ".txt")).Where(l => l.Trim().Length > 0 && !l.StartsWith('#')).ToList();
        var based = lines[0].StartsWith("base ", StringComparison.Ordinal) ? lines[0][5..].Trim() : throw new FormatException($"{name}.txt says no base.");
        var of = DaxBook.Read(based);
        var book = new CubeBook { Name = name, of = of, Hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(of.Hash + string.Join('\n', lines))))[..12] };
        foreach (var line in lines.Skip(1))
        {
            var space = line.IndexOf(' ');
            book.steps.Add((line[..space], line[(space + 1)..].Trim()));
        }
        return book;
    }

    /// <summary>The model as the engine has it.</summary>
    /// <param name="kinds">The kinds of steps to take; null for all.</param>
    public DataModel Build(string[]? kinds = null)
    {
        var model = of.Build();
        foreach (var (word, rest) in steps.Where(s => kinds == null || kinds.Contains(s.Word)))
        {
            var (name, value) = word is "hide" or "dates" or "sort" ? (rest, "") : DaxBook.Definition(rest);
            if (word == "hide" && !rest.Contains('['))
            {
                model[rest]!.Hidden = true;
                continue;
            }
            if (word == "sort")
                (name, value) = (rest[..(rest.IndexOf(']') + 1)], rest[(rest.IndexOf(']') + 1)..].Trim()[3..]);
            var (tableName, item) = DaxBook.Column(name);
            var table = model[tableName] ?? throw new FormatException($"{Name}.txt: no table {tableName}.");
            switch (word)
            {
                case "column":
                    table.AddColumn(item, value);
                    break;
                case "sort":
                    table[item]!.SortBy = table[value]!;
                    break;
                case "hierarchy":
                    var hierarchy = table.AddHierarchy(item);
                    foreach (var level in value.Split(','))
                    {
                        var words = level.Trim().Split(" as ");
                        hierarchy.Levels.Add(new ModelLevel(words[^1], table[words[0]]!));
                    }
                    break;
                case "format":
                    if (table[item] is { } shown)
                        shown.Format = value;
                    else
                        model.Measure(item)!.Format = value;
                    break;
                case "hide":
                    if (table[item] is { } column)
                        column.Hidden = true;
                    else if (model.Measure(item) is { } measure)
                        measure.Hidden = true;
                    else
                        table.Hierarchies.First(h => h.Name == item).Hidden = true;
                    break;
                case "dates":
                    table.DateColumn = table[item];
                    break;
                case "measure":
                    table.AddMeasure(item, value);
                    break;
                case "implicit":
                    table.AddMeasure(item, value).Implicit = true;
                    break;
                case "kpi":
                    var parts = value.Split('|').Select(p => p.Trim()).ToArray();
                    model.Measure(item)!.Kpi = new ModelKpi { Target = parts[0], Status = parts[1], StatusPicture = parts[2], Trend = parts.Length > 3 ? parts[3] : "", TrendPicture = parts.Length > 4 ? parts[4] : "" };
                    break;
                default:
                    throw new FormatException($"{Name}.txt: {word}");
            }
        }
        return model;
    }

    /// <summary>The workbook with the model, for Excel to open and for a look at it.</summary>
    /// <param name="kinds">The kinds of steps to take; null for all.</param>
    public string Workbook(string[]? kinds = null) => Write(kinds == null ? Hash : string.Join('-', kinds), Build(kinds), []);

    /// <summary>The workbook with the model and some formulas of a file of questions.</summary>
    public string Workbook(string name, IEnumerable<CubeQuestion> formulas) => Write(name, Build(), formulas);

    /// <summary>A cell with 1+1: where it shows nothing, Excel has not calculated the workbook, and what the other cells show is no answer.</summary>
    public const string Control = "Z999";

    /// <summary>Where a workbook made of the model goes.</summary>
    public string PathOf(string name)
    {
        var path = Path.GetFullPath(Path.Combine(Repo.Root, "artifacts", "xlsx", "cube", $"{Name}-{name}.xlsx"));
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        return path;
    }

    string Write(string name, DataModel model, IEnumerable<CubeQuestion> formulas)
    {
        var path = PathOf(name);
        using var book = FreeSlate.Workbook.Create("Sheet1", "Sheet2");
        foreach (var question in formulas)
        {
            var place = RangeRef.Parse(question.Cell);
            book.Sheets[0].SetFormula(place.Row, place.Column, question.What);
        }
        var control = RangeRef.Parse(Control);
        book.Sheets[0].SetFormula(control.Row, control.Column, "1+1");
        book.WriteModel(model);
        book.Save(path);
        return path;
    }
}
