namespace FreeSlate.Xlsx;

public sealed partial class DefinedNames
{
    (Worksheet? Sheet, string[] Names) latest = (null, []);

    /// <summary>
    /// The names a program means that has names put into formulas and says none: not all, as the documentation has it, but those that were defined, renamed or put into formulas by the
    /// last command while this sheet was the active one; none after a name was taken away (measured).
    /// </summary>
    internal IReadOnlyList<string> LatestOn(Worksheet sheet) => ReferenceEquals(latest.Sheet, sheet) ? latest.Names : [];

    internal void Latest(params DefinedName[] names) => latest = (book.Sheets.Count > 0 ? book.ActiveSheet : null, [.. names.Select(n => n.Name)]);

    internal void Latest(Worksheet sheet, IEnumerable<string> names) => latest = (sheet, [.. names]);
}
