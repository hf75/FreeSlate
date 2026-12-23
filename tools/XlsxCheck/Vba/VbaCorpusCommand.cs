using System.IO.Compression;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Vba.Compiling;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Vba;

namespace XlsxCheck.Vba;

/// <summary>
/// The macros of all workbooks of the machine's collections, read and compiled as they would be before they run, which none of them does: what the compiler
/// refuses, and which members of Excel's objects they use that do not work here. Where the type of an object is not known before the macro runs, its
/// members are looked for by name in all types of the libraries.
/// </summary>
public sealed class VbaCorpusCommand : ICheckCommand
{
    public string Name => "vba-corpus";

    public string Help => "vba-corpus [name]… [--all]         the macros of all workbooks compiled, and the members of Excel's objects they use that do not work yet; --all names every one";

    public int Run(List<string> words, List<string> options)
    {
        var (books, modules, procedures) = (0, 0, 0);
        var errors = new Dictionary<string, List<string>>();
        // What is used: how often, and in how many workbooks.
        var used = new Dictionary<(string Name, VbaSupport Support), (int Times, HashSet<string> Books)>();
        var said = new List<string>();
        var (every, latest) = (new object(), Names());
        Parallel.ForEach(VbaFilesCommand.Files(words).Where(IsWorkbook), new ParallelOptions { MaxDegreeOfParallelism = 4 }, file =>
        {
            if (!HasProject(file))
                return;
            var name = Path.GetFileName(file);
            try
            {
                using var book = Workbook.Open(file);
                if (book.Macros is not { } project)
                    return;
                var excel = new ExcelApplication();
                excel.Open(book);
                var machine = excel.Machine(book)!;
                var wrong = machine.Compile();
                lock (every)
                {
                    books++;
                    modules += project.Modules.Count;
                    foreach (var error in wrong)
                    {
                        var key = $"{error.Code}: {error.Message}";
                        (errors.TryGetValue(key, out var places) ? places : errors[key] = []).Add($"{name} {error.Module} {error.Line + 1}: {project[error.Module]?.Code.Split('\n').ElementAtOrDefault(error.Line)?.Trim()}");
                    }
                    foreach (var procedure in machine.Program.Modules.SelectMany(m => m.Procedures))
                    {
                        procedures++;
                        foreach (var link in procedure.Links)
                        {
                            switch (link)
                            {
                                case VbaTypeMember member when member.DeclaringType.Library is { } library && (library == ExcelLibrary.Library || library == OfficeLibrary.Library || library == ProjectLibrary.Library):
                                    Use($"{member.DeclaringType.Name}.{member.Name}", member.Support);
                                    break;
                                case LateCall late when latest.TryGetValue(late.Name, out var support):
                                    Use($"?.{late.Name}", support);
                                    break;
                            }
                        }
                    }
                }
            }
            catch (Exception e) when (e is InvalidDataException or NotSupportedException or FormatException or InvalidOperationException or PasswordException)
            {
                lock (every)
                    said.Add($"{name}: not opened: {e.Message}");
            }
            catch (Exception e)
            {
                lock (every)
                    said.Add($"{name}: FAILED: {e}");
            }

            void Use(string member, VbaSupport support)
            {
                var (times, places) = used.TryGetValue((member, support), out var known) ? known : (0, []);
                places.Add(name);
                used[(member, support)] = (times + 1, places);
            }
        });
        foreach (var line in said.Order(StringComparer.Ordinal))
            Console.WriteLine(line);
        var shown = options.Contains("--all") ? int.MaxValue : 25;
        foreach (var (error, places) in errors.OrderByDescending(e => e.Value.Count).Take(shown))
            Console.WriteLine($"{places.Count,5} times {error}   ({places[0]})");
        foreach (var support in new[] { VbaSupport.Missing, VbaSupport.Refused, VbaSupport.Harmless })
        {
            var those = used.Where(u => u.Key.Support == support).OrderByDescending(u => u.Value.Books.Count).ThenByDescending(u => u.Value.Times).ToList();
            if (those.Count > 0)
                Console.WriteLine($"{support}: " + string.Join(", ", those.Take(shown == 25 ? 80 : shown).Select(u => $"{u.Key.Name} {u.Value.Times} ({u.Value.Books.Count})")) + (those.Count > 80 && shown == 25 ? $" and {those.Count - 80} more" : ""));
        }
        var by = used.ToLookup(u => u.Key.Support, u => u.Value.Times);
        Console.WriteLine($"vba-corpus: {books} workbooks with {modules} modules and {procedures} procedures; {errors.Values.Sum(e => e.Count)} mistakes for the compiler; "
                          + $"members of Excel's objects used: " + string.Join(", ", new[] { VbaSupport.Works, VbaSupport.Harmless, VbaSupport.Refused, VbaSupport.Missing }.Select(s => $"{by[s].Count()} {s.ToString().ToLowerInvariant()} ({by[s].Sum()} times)")));
        return said.Exists(s => s.Contains("FAILED", StringComparison.Ordinal)) ? 1 : 0;
    }

    static bool IsWorkbook(string file) => Path.GetExtension(file).ToLowerInvariant() is ".xls" or ".xlt" or ".xla" or ".xlsm" or ".xltm" or ".xlam" or ".xlsb";

    /// <summary>Whether a package has a project; a compound file is opened to know.</summary>
    static bool HasProject(string file)
    {
        var head = new byte[2];
        using (var stream = File.OpenRead(file))
        {
            if (stream.ReadAtLeast(head, 2, throwOnEndOfStream: false) < 2)
                return false;
        }
        if (head[0] != 'P' || head[1] != 'K')
            return true;
        try
        {
            using var zip = ZipFile.OpenRead(file);
            return zip.Entries.Any(e => e.FullName.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase));
        }
        catch (InvalidDataException)
        {
            return false;
        }
    }

    /// <summary>The members of all types by name, with the best any of them does.</summary>
    static Dictionary<string, VbaSupport> Names()
    {
        var names = new Dictionary<string, VbaSupport>(StringComparer.OrdinalIgnoreCase);
        foreach (var member in new[] { ExcelLibrary.Library, OfficeLibrary.Library, ProjectLibrary.Library }.SelectMany(l => l.Types).SelectMany(t => t.All).SelectMany(t => t.Members))
        {
            if (!names.TryGetValue(member.Name, out var known) || member.Support < known)
                names[member.Name] = member.Support;
        }
        return names;
    }
}
