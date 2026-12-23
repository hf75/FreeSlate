namespace XlsxCheck.Model;

/// <summary>A step of a script of tests/corpus/xlsx/questions/model: a word, what follows it on the line, and the lines between "&lt;&lt;" and "&gt;&gt;".</summary>
sealed record ModelStep(string Word, string Rest, List<string> Lines);

/// <summary>
/// Scripts that tell Excel to make a workbook with a data model:
/// <code>
/// table Sales &lt;&lt;              a table on a sheet of its own: cells between tabs, the first row the headers; 'text, d2024-01-31, true, numbers
/// tomodel Sales               and into the model
/// query Things &lt;&lt;            a query of Power Query in its language
/// load Things                 and into the model
/// measure Sales|Total|SUM(Sales[Amount])|whole:true|what it is about
/// relate Sales[Item]|Items[Item]|inactive
/// pivot Sales[Amount]|sum|Sum of Amount    into the values of a pivot table, for which Excel makes a measure of its own
/// open external/…             a workbook of the projects instead of one of its own
/// </code>
/// </summary>
sealed record ModelScript(string Name, string Hash, List<ModelStep> Steps)
{
    public static string Folder => Path.Combine(Repo.Corpus, "questions", "model");

    /// <summary>Where the workbooks Excel makes of the scripts stay (not committed).</summary>
    public static string Artifacts => Path.GetFullPath(Path.Combine(Repo.Artifacts, "model"));

    /// <summary>Excel's workbook of the script.</summary>
    public string Workbook => Path.Combine(Artifacts, Name + ".xlsx");

    /// <summary>What Excel says about it: next to the script, but for a workbook of another project next to that, as its contents are not ours to commit.</summary>
    public string Answers => Path.Combine(Steps.Exists(s => s.Word == "open") ? Artifacts : Folder, Name + ".answers");

    public static List<ModelScript> All(List<string> names) =>
        [.. Directory.GetFiles(Folder, "*.txt").Order(StringComparer.Ordinal).Select(Read).Where(s => names.Count == 0 || names.Contains(s.Name))];

    static ModelScript Read(string file)
    {
        var steps = new List<ModelStep>();
        var lines = File.ReadAllLines(file);
        for (var i = 0; i < lines.Length; i++)
        {
            var line = lines[i];
            if (line.Length == 0 || line[0] == '#')
                continue;
            var text = new List<string>();
            if (line.EndsWith("<<", StringComparison.Ordinal))
            {
                while (++i < lines.Length && lines[i] != ">>")
                    text.Add(lines[i]);
                line = line[..^2].TrimEnd();
            }
            var space = line.IndexOf(' ');
            steps.Add(new ModelStep(space < 0 ? line : line[..space], space < 0 ? "" : line[(space + 1)..], text));
        }
        var hash = Convert.ToHexStringLower(System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(string.Join('\n', lines))))[..16];
        return new ModelScript(Path.GetFileNameWithoutExtension(file), hash, steps);
    }

    /// <summary>Excel's answers to the script; null where it was not asked, or about another version of it.</summary>
    public List<string>? Answered()
    {
        if (!File.Exists(Answers))
            return null;
        var lines = File.ReadAllLines(Answers);
        return lines.Length > 0 && lines[0].StartsWith("# " + Hash, StringComparison.Ordinal) ? [.. lines[1..]] : null;
    }

    public void Answer(string version, List<string> facts) => File.WriteAllLines(Answers, [$"# {Hash} {version}", .. facts]);
}
