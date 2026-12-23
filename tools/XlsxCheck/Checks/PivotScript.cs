using System.Text;
using System.Text.Json;

namespace XlsxCheck.Checks;

/// <summary>
/// A pivot table of our own, as a file of tests/corpus/xlsx/questions/pivot says how to make it: Excel makes it through
/// its object model (XlsxCheck pivottruth), the engine through its API (XlsxCheck pivot), from the same data.
/// <code>
/// # a comment
/// data sales                      the source workbook (PivotData), its data on the sheet Data from A1 on
/// source Data!A1:F61              the range the cache is made of (or: source table Sales / source name Sales)
/// table Sales Data!A1:F61         a table over the data first, for a source that names it
/// name Sales Data!$A$1:$F$61      a defined name over the data first
/// place Pivot!A3                  where the pivot table goes: a sheet made for it (or Data!H3 beside the data)
/// row Region                      a field on the rows, after those there already; column, page likewise
/// value Amount sum "Sum of it"    a field summed up: sum, count, average, max, min, product, countNums, stdDev,
///                                 stdDevp, var, varp; the caption is Excel's own where none is given
/// layout tabular                  compact, outline or tabular, for the table and all its fields
/// set table RowGrand false        a property of the table, as Excel's object model names it
/// set field Region Subtotals off  a property of a field (the Subtotals off, or one function: sum, count …)
/// set values LayoutForm xlTabular a property of the values field (several data fields)
/// set data "Sum of Amount" Calculation percentOfTotal   a property of a data field
/// hide Region East                an item hidden
/// filter Region West              a page field shows one item
/// sort Region descending [Sum of Amount]   sorted by the items or by a data field's values
/// group When months quarters years         dates grouped by these periods (seconds … years)
/// group Age 10 20 5               numbers grouped from 10 to 20 in steps of 5 (auto for an end found in the data)
/// calcfield Profit =Amount*0.1    a calculated field
/// calcitem Region EastWest =East+West   a calculated item of a field
/// datapos rows 1                  the values field (several data fields) on the rows, at a position
/// refresh                         the table refreshed again
/// change Data!E2 5                a cell of the source changed (before a refresh)
/// numberformat Data!C2:C7 "0.00"  a number format for cells of the source
/// remove Region, removedata Total   a field taken off its axis, a data field taken away
/// ungroup Date                    a field's groups taken away again
/// groupitems Region East West     items grouped by hand
/// pfilter Rep xlTopCount 2 Total  a filter of the field's labels, dates or values, as Excel's object model names it
/// ask "=GETPIVOTDATA(…)"          a formula about the table, on a sheet of its own
/// consolidate North!A1:D4 North   a range to consolidate, with its items of the page fields: before "place", in place of a source
/// do table ShowPages Region       a method of the table (field A …, cache …), as Excel's object model names it
/// </code>
/// </summary>
public sealed class PivotScript
{
    public required string Name { get; init; }
    public required string Path { get; init; }
    public required string Text { get; init; }
    public string Data { get; private set; } = "sales";
    public List<PivotStep> Steps { get; } = [];

    /// <summary>The hash of the script's text: answers given to another text are asked anew.</summary>
    public string Hash => Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(Encoding.UTF8.GetBytes(Text)))[..16];

    public static PivotScript Read(string path)
    {
        var text = File.ReadAllText(path).Replace("\r\n", "\n", StringComparison.Ordinal);
        var script = new PivotScript { Name = System.IO.Path.GetFileNameWithoutExtension(path), Path = path, Text = text };
        var number = 0;
        foreach (var raw in text.Split('\n'))
        {
            number++;
            var line = raw.Trim();
            if (line.Length == 0 || line.StartsWith('#'))
                continue;
            var words = Words(line, path, number);
            if (words[0] == "data")
                script.Data = words[1];
            else
                script.Steps.Add(new PivotStep(words[0], words[1..], number, line));
        }
        return script;
    }

    /// <summary>A line of a script by itself.</summary>
    public static PivotStep Step(string line, int number) => Words(line, "", number) is var words ? new PivotStep(words[0], words[1..], number, line) : null!;

    /// <summary>The words of a line: separated by spaces, a JSON string in quotes as one word.</summary>
    static string[] Words(string line, string path, int number)
    {
        var words = new List<string>();
        var at = 0;
        while (at < line.Length)
        {
            if (line[at] == ' ')
            {
                at++;
                continue;
            }
            if (line[at] == '"')
            {
                var end = at + 1;
                while (end < line.Length && line[end] != '"')
                    end += line[end] == '\\' ? 2 : 1;
                if (end >= line.Length)
                    throw new FormatException($"{path}:{number}: a quote is not closed");
                words.Add(JsonSerializer.Deserialize<string>(line[at..(end + 1)])!);
                at = end + 1;
                continue;
            }
            var stop = line.IndexOf(' ', at);
            if (stop < 0)
                stop = line.Length;
            words.Add(line[at..stop]);
            at = stop;
        }
        return [.. words];
    }

    /// <summary>The scripts of a folder, or the files given.</summary>
    public static List<PivotScript> All(IEnumerable<string> filters)
    {
        var folder = Folder;
        var wanted = filters.ToList();
        return Directory.GetFiles(folder, "*.txt").Order(StringComparer.Ordinal)
            .Where(f => wanted.Count == 0 || wanted.Any(w => System.IO.Path.GetFileName(f).Contains(w, StringComparison.OrdinalIgnoreCase)))
            .Select(Read).ToList();
    }

    /// <summary>Where the scripts and Excel's answers are.</summary>
    public static string Folder => System.IO.Path.Combine(Repo.Corpus, "questions", "pivot");
}

/// <summary>A line of a script: what to do and with what.</summary>
public sealed record PivotStep(string Verb, string[] Args, int Line, string Text)
{
    public string Arg(int index) => index < Args.Length ? Args[index] : throw new FormatException($"line {Line}: '{Text}' needs more words");
}
