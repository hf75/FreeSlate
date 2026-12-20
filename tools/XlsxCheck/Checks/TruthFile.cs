using System.IO.Compression;
using System.Text.Json;

namespace XlsxCheck.Checks;

/// <summary>What Excel said about a workbook (see Excel.Truth), read back from its truth.json.gz.</summary>
public sealed class TruthFile
{
    /// <summary>A cell: Formula as Excel shows it now (Formula2), Legacy as it showed it before dynamic arrays (Formula).</summary>
    public sealed record Cell(int Row, int Column, object? Value, string? Formula, string? Text, string? Legacy);

    public sealed class Sheet
    {
        public string Name = "";
        public string Kind = "";
        public int Visible;
        public string? Used;
        public bool TooLarge;

        /// <summary>The sheet is protected and hides its formulas: the answers have values only.</summary>
        public bool FormulasHidden;
        public List<Cell> Cells = [];
    }

    /// <summary>An error value as Excel's automation numbers it (2007 for #DIV/0!).</summary>
    public sealed record Error(int Code);

    public string? Skipped, Failure, Excel;
    public bool Date1904;
    public List<Sheet> Sheets = [];
    public List<(string Name, string? RefersTo, bool Visible)> Names = [];

    /// <summary>The cells a full calculation gave another value: sheet index, row, column, new value.</summary>
    public List<(int Sheet, int Row, int Column, object? Value)> Recalculated = [];

    /// <summary>More cells changed than the answers hold.</summary>
    public bool RecalculatedTruncated;

    public static string PathOf(string name) => Path.Combine(Repo.ArtifactsOf(name), "truth.json.gz");

    public static TruthFile? Load(string name)
    {
        var path = PathOf(name);
        if (!File.Exists(path))
            return null;
        using var file = File.OpenRead(path);
        using var zip = new GZipStream(file, CompressionMode.Decompress);
        return Parse(zip);
    }

    public static TruthFile Parse(Stream json)
    {
        using var document = JsonDocument.Parse(json);
        var root = document.RootElement;
        var truth = new TruthFile();
        if (root.TryGetProperty("skipped", out var skipped))
            truth.Skipped = skipped.GetString();
        if (root.TryGetProperty("error", out var error))
            truth.Failure = error.GetString();
        if (!root.TryGetProperty("sheets", out var sheets))
            return truth;
        truth.Excel = root.GetProperty("excel").GetString();
        truth.Date1904 = root.GetProperty("date1904").GetBoolean();
        foreach (var s in sheets.EnumerateArray())
        {
            var sheet = new Sheet
            {
                Name = s.GetProperty("name").GetString()!,
                Kind = s.GetProperty("kind").GetString()!,
                Visible = s.GetProperty("visible").GetInt32(),
                Used = s.TryGetProperty("used", out var used) ? used.GetString() : null,
                TooLarge = s.TryGetProperty("tooLarge", out _),
                FormulasHidden = s.TryGetProperty("formulasHidden", out _),
            };
            if (s.TryGetProperty("cells", out var cells))
            {
                foreach (var c in cells.EnumerateArray())
                    sheet.Cells.Add(new Cell(c[0].GetInt32() - 1, c[1].GetInt32() - 1, Value(c[2]), c[3].GetString(), c[4].GetString(),
                        c.GetArrayLength() > 5 ? c[5].GetString() : c[3].GetString()));
            }
            truth.Sheets.Add(sheet);
        }
        if (root.TryGetProperty("names", out var names))
        {
            foreach (var n in names.EnumerateArray())
                truth.Names.Add((n.GetProperty("name").GetString()!, n.GetProperty("refersTo").GetString(), n.GetProperty("visible").GetBoolean()));
        }
        truth.RecalculatedTruncated = root.TryGetProperty("recalculatedTruncated", out _);
        if (root.TryGetProperty("recalculated", out var recalculated))
        {
            foreach (var c in recalculated.EnumerateArray())
                truth.Recalculated.Add((c[0].GetInt32(), c[1].GetInt32() - 1, c[2].GetInt32() - 1, Value(c[3])));
        }
        return truth;
    }

    static object? Value(JsonElement element) => element.ValueKind switch
    {
        JsonValueKind.Number => element.GetDouble(),
        JsonValueKind.String => element.GetString(),
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Object => new Error(element.GetProperty("e").GetInt32()),
        _ => null,
    };
}
