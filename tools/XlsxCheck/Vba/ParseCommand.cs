using FreeSlate.Vba;
using FreeSlate.Vba.Syntax;

namespace XlsxCheck.Vba;

/// <summary>
/// What programs others wrote look like to the engine's reader of VBA: every piece of code in Microsoft's documentation (read on this machine only, nothing of it is in the repository) and
/// every module in the projects of the machine's collections. Shows how many are read, and what is wrong with the others; whoever looks at those (--all) finds a mistake in the text, or
/// one of the reader's.
/// </summary>
public sealed class ParseCommand : ICheckCommand
{
    public string Name => "vba-parse";

    public string Help => "vba-parse docs|projects [name]… [--all]    reads all code of Microsoft's documentation, or of the projects in the files of the collections";

    static string Documents => Path.Combine(Repo.Data, "scratch", "xlsx-work", "docs", "vba-docs");

    public int Run(List<string> words, List<string> options)
    {
        if (words.Count == 0 || words[0] is not ("docs" or "projects"))
        {
            Console.Error.WriteLine(Help);
            return 1;
        }
        var filters = words[1..];
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var pieces = (words[0] == "docs" ? Blocks(filters) : Modules(filters)).ToList();
        var read = clock.Elapsed;
        clock.Restart();
        var refused = new List<(string Name, string Code, string Line)>();
        long lines = 0;
        foreach (var (name, code, isPiece) in pieces)
        {
            var (errors, above) = (VbaParser.Read("Module1", code).Errors, 0);
            lines += code.AsSpan().Count('\n');
            // Statements that stand alone, as they do in explanations.
            if (errors.Count > 0 && isPiece && VbaParser.Read("Module1", "Sub Piece()\n" + code + "\nEnd Sub").Errors is { } others && others.Count < errors.Count)
                (errors, above) = (others, 1);
            if (errors.Count > 0)
                refused.Add((name, errors[0].Code.ToString(), code.Split('\n').ElementAtOrDefault(errors[0].Line - above)?.Trim() ?? ""));
        }
        foreach (var kind in refused.GroupBy(r => r.Code).OrderByDescending(g => g.Count()))
        {
            Console.WriteLine($"{kind.Count(),6} {kind.Key}");
            if (options.Contains("--all"))
            {
                foreach (var (name, _, line) in kind)
                    Console.WriteLine($"         {name}: {line}");
            }
        }
        Console.WriteLine($"vba-parse: {pieces.Count - refused.Count} of {pieces.Count} pieces read, {refused.Count} refused; {lines} lines in {clock.Elapsed.TotalMilliseconds:0} ms");
        return 0;
    }

    /// <summary>The pieces of code of the documentation: what stands between two lines "```", if it is said to be VBA or not said to be anything else.</summary>
    static IEnumerable<(string Name, string Code, bool IsPiece)> Blocks(List<string> filters)
    {
        if (!Directory.Exists(Documents))
        {
            Console.WriteLine("vba-parse: the documentation is not on this machine");
            yield break;
        }
        foreach (var file in Directory.EnumerateFiles(Documents, "*.md", SearchOption.AllDirectories).Where(f => filters.Count == 0 || filters.Exists(w => f.Contains(w, StringComparison.OrdinalIgnoreCase))).Order(StringComparer.Ordinal))
        {
            List<string>? block = null;
            var number = 0;
            foreach (var line in File.ReadLines(file))
            {
                var mark = line.TrimStart();
                if (!mark.StartsWith("```", StringComparison.Ordinal))
                    block?.Add(line);
                else if (block != null)
                {
                    yield return ($"{Path.GetRelativePath(Documents, file).Replace('\\', '/')} {++number}", string.Join('\n', block), true);
                    block = null;
                }
                else if (mark[3..].Trim() is "vb" or "vba")
                    block = [];
                else
                    block = null;
            }
        }
    }

    static IEnumerable<(string Name, string Code, bool IsPiece)> Modules(List<string> filters)
    {
        foreach (var file in VbaFilesCommand.Files(filters))
        {
            foreach (var (name, bytes, _) in VbaFilesCommand.Projects(file))
            {
                VbaProject project;
                try
                {
                    project = VbaProject.Read(bytes);
                }
                catch (InvalidDataException)
                {
                    continue;
                }
                foreach (var module in project.Modules)
                    yield return ($"{name}/{module.Name}", module.Code, false);
            }
        }
    }
}
