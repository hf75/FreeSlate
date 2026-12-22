namespace XlsxCheck;

/// <summary>Well-known folders of the repository, and the workbooks to check by name.</summary>
public static class Repo
{
    public static string Root { get; } = FindRoot();

    /// <summary>Test workbooks of our own; those of the machine only live in a subfolder "local" (not committed).</summary>
    public static string Corpus => Path.Combine(Root, "tests", "corpus", "xlsx");

    /// <summary>
    /// Where the downloaded workbooks and Excel's answers are: this checkout, or the one FREESLATE_DATA names (a second
    /// working tree of the repository shares them with the first that way and does not fetch and ask again).
    /// </summary>
    public static string Data { get; } = Environment.GetEnvironmentVariable("FREESLATE_DATA") is { Length: > 0 } data ? data : Root;

    /// <summary>Workbooks of other projects, downloaded by `fetch` (not committed, see <see cref="ExternalWorkbooks"/>).</summary>
    public static string External => Path.Combine(Data, "spec", "downloads", "testbooks");

    /// <summary>Excel 97-2003 workbooks (.xls) of the same projects, downloaded by `fetch --xls` (not committed).</summary>
    public static string ExternalXls => Path.Combine(Data, "spec", "downloads", "testbooks-xls");

    /// <summary>Binary workbooks (.xlsb) of the same projects, downloaded by `fetch --xlsb` (not committed).</summary>
    public static string ExternalXlsb => Path.Combine(Data, "spec", "downloads", "testbooks-xlsb");

    /// <summary>OpenDocument spreadsheets of the same projects, downloaded by `fetch --ods` (not committed).</summary>
    public static string ExternalOds => Path.Combine(Data, "spec", "downloads", "testbooks-ods");

    /// <summary>OpenDocument spreadsheets: packed and flat.</summary>
    public static readonly string[] OdsExtensions = [".ods", ".fods"];

    /// <summary>What Excel says about each workbook (not committed).</summary>
    public static string Artifacts => Path.Combine(Data, "artifacts", "xlsx");

    /// <summary>The lines the checks keep from run to run, in this checkout (not committed).</summary>
    public static string Runs => Path.Combine(Root, "artifacts", "xlsx", "runs");

    /// <summary>Excel's Open XML formats: workbook, macro-enabled workbook and their templates.</summary>
    public static readonly string[] Extensions = [".xlsx", ".xlsm", ".xltx", ".xltm"];

    const string ExternalPrefix = "external/";

    /// <summary>
    /// All workbooks by name: a file of the corpus by its path there ("generated/numbers.xlsx"), one of another project
    /// as "external/&lt;source&gt;/…"; the extension is part of the name (a .xlsx and a .xlsm may share the rest).
    /// </summary>
    public static List<string> Workbooks()
    {
        var names = new List<string>();
        foreach (var (folder, prefix) in new[] { (Corpus, ""), (External, ExternalPrefix) })
        {
            if (!Directory.Exists(folder))
                continue;
            names.AddRange(Directory.GetFiles(folder, "*", SearchOption.AllDirectories)
                .Where(f => Extensions.Contains(Path.GetExtension(f), StringComparer.OrdinalIgnoreCase)
                            && !Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal))
                .Select(f => prefix + Path.GetRelativePath(folder, f).Replace('\\', '/')));
        }
        names.Sort(StringComparer.Ordinal);
        return names;
    }

    /// <summary>The file of a workbook named as <see cref="Workbooks"/> names it.</summary>
    public static string File(string name) =>
        name.StartsWith(ExternalPrefix, StringComparison.Ordinal)
            ? Path.Combine(External, name[ExternalPrefix.Length..].Replace('/', Path.DirectorySeparatorChar))
            : Path.Combine(Corpus, name.Replace('/', Path.DirectorySeparatorChar));

    /// <summary>
    /// The passwords the projects' test files are protected with, by a part of the file's name. Two more are protected
    /// with passwords their projects do not tell (calamine's password_protected.xlsx, PhpSpreadsheet's
    /// agile-encrypted-excel.xlsx): those stay closed, to the engine as to Excel.
    /// </summary>
    static readonly (string Name, string Password)[] Passwords =
    [
        ("passtika", "tika"), ("encryptAES", "password"), ("encryptSHA1", "password"), ("encryptSHA512", "password"),
        ("xor-encryption-abc", "abc"),
    ];

    /// <summary>The password of a protected test workbook, null for the others.</summary>
    public static string? Password(string name)
    {
        foreach (var (part, password) in Passwords)
        {
            if (name.Contains(part, StringComparison.OrdinalIgnoreCase))
                return password;
        }
        return null;
    }

    /// <summary>Opens a file as a program does that does not know its kind, and holds the kind found against the one expected.</summary>
    public static FreeSlate.Workbook Opened(byte[] bytes, FreeSlate.Xlsx.WorkbookFormat expected)
    {
        var book = FreeSlate.Workbook.Open(bytes);
        return book.Format == expected ? book : throw new InvalidOperationException($"The file was taken for {book.Format} instead of {expected}.");
    }

    /// <summary>The folder that holds what was measured for a workbook.</summary>
    public static string ArtifactsOf(string name) => Path.Combine(Artifacts, name.Replace('/', Path.DirectorySeparatorChar));

    /// <summary>The workbooks whose names hold one of the filters (all without filters).</summary>
    public static List<string> Selected(IEnumerable<string> filters)
    {
        var wanted = filters.ToList();
        var all = Workbooks();
        return wanted.Count == 0 ? all : all.Where(n => wanted.Any(w => n.Contains(w, StringComparison.OrdinalIgnoreCase))).ToList();
    }

    static string FindRoot()
    {
        foreach (var start in new[] { Directory.GetCurrentDirectory(), AppContext.BaseDirectory })
        {
            for (var dir = new DirectoryInfo(start); dir != null; dir = dir.Parent)
            {
                if (System.IO.File.Exists(Path.Combine(dir.FullName, "tools", "XlsxCheck", "XlsxCheck.csproj")))
                    return dir.FullName;
            }
        }
        throw new InvalidOperationException("Repository root not found (looked for tools/XlsxCheck/XlsxCheck.csproj).");
    }
}
