using System.IO.Compression;
using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Make;

namespace XlsxCheck;

/// <summary>A command that stands in a file of its own: the program finds every class that is one.</summary>
public interface ICheckCommand
{
    string Name { get; }

    /// <summary>What it does, for the list of all commands.</summary>
    string Help { get; }

    /// <summary>Runs the command with the words after its name and the options ("--…") among them.</summary>
    int Run(List<string> words, List<string> options);
}

/// <summary>
/// Steps of the check `small` that stand in a file of their own: what needs no questions to Excel once it was measured.
/// `XlsxCheck small name` runs those of one file.
/// </summary>
public abstract class SmallSteps
{
    public abstract string Name { get; }

    public int Steps { get; private set; }
    public int Wrong { get; private set; }

    /// <summary>Takes the steps; the folder is empty and deleted afterwards.</summary>
    public abstract void Run(string folder);

    protected void Is<T>(string what, T wanted, T got)
    {
        Steps++;
        if (EqualityComparer<T>.Default.Equals(wanted, got))
            return;
        Wrong++;
        Console.WriteLine($"  {Name}: {what}: wanted {wanted}, got {got}");
    }

    protected void Refused<T>(string what, Action step) where T : Exception
    {
        Steps++;
        try
        {
            step();
        }
        catch (T)
        {
            return;
        }
        Wrong++;
        Console.WriteLine($"  {Name}: {what}: not refused");
    }
}

/// <summary>Words of the scripts in questions/make that stand in a file of their own.</summary>
public abstract class MakeWords
{
    /// <summary>
    /// The scripts these words are for, by the beginning of their names ("23-", or several: "45- 46-"): there they come before
    /// those of all other classes, elsewhere they are none, so that a word may mean another thing in another script. Null for
    /// words of every script.
    /// </summary>
    public virtual string? Scripts => null;

    /// <summary>Does a line with the engine; false where its word is none of these.</summary>
    public abstract bool Engine(Workbook book, Worksheet sheet, MakeLine line);

    /// <summary>Does it with Excel, on the application, the workbook and the sheet of its object model.</summary>
    public abstract bool Excel(dynamic app, dynamic book, dynamic sheet, MakeLine line);

    /// <summary>Whether a line asks for several changes one after the other, of which those before a refused one stay.</summary>
    public virtual bool Several(MakeLine line) => false;

    /// <summary>What the engine's workbook of a block is given before it is saved, as Excel does it by itself then.</summary>
    public virtual void Finish(Workbook book) { }

    /// <summary>
    /// What a saved workbook says beyond what <see cref="MakeFacts"/> tells of every one. Only where the scripts of these words
    /// are concerned: the answers kept for the others do not have such lines.
    /// </summary>
    public virtual IEnumerable<string> Facts(ZipArchive file) => [];
}

/// <summary>The classes of this program that add to its checks.</summary>
public static class Extensions
{
    public static readonly IReadOnlyList<ICheckCommand> Commands = All<ICheckCommand>();
    public static readonly IReadOnlyList<SmallSteps> Steps = All<SmallSteps>();
    public static readonly IReadOnlyList<MakeWords> Words = All<MakeWords>();

    /// <summary>The classes whose words a line may have, those for its script first.</summary>
    public static IEnumerable<MakeWords> WordsOf(MakeLine line) =>
        Words.Where(w => w.Scripts == null || w.Scripts.Split(' ').Any(s => line.Script.StartsWith(s, StringComparison.Ordinal))).OrderBy(w => w.Scripts == null);

    static List<T> All<T>() =>
        [.. typeof(Extensions).Assembly.GetTypes().Where(t => !t.IsAbstract && typeof(T).IsAssignableFrom(t))
            .OrderBy(t => t.FullName, StringComparer.Ordinal).Select(t => (T)Activator.CreateInstance(t, true)!)];
}
