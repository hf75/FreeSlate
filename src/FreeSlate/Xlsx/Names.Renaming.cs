using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Formulas;

namespace FreeSlate.Xlsx;

public sealed partial class DefinedNames
{
    /// <summary>
    /// Gives a name another one. Formulas that use it name it anew: those of cells, of other names, of charts, validations and formats by condition (measured: =first*2 is =second*2 when first becomes second).
    /// </summary>
    /// <exception cref="ArgumentException">The new name cannot be a name.</exception>
    /// <exception cref="InvalidOperationException">Another name of the workbook, or of the same sheet, is called so already.</exception>
    public void Rename(DefinedName name, string to)
    {
        ArgumentNullException.ThrowIfNull(name);
        ArgumentException.ThrowIfNullOrEmpty(to);
        if (!index.TryGetValue((name.Name, name.Sheet), out var known) || known != name)
            throw new ArgumentException("The name is not in the workbook.", nameof(name));
        if (name.Name == to)
            return;
        if (!FormulaParser.IsName(to))
            throw new ArgumentException($"'{to}' cannot be a name: it has to begin with a letter or an underscore, have no spaces, and not read as a cell.", nameof(to));
        if (index.TryGetValue((to, name.Sheet), out var other) && other != name)
            throw new InvalidOperationException($"There is a name {to} already.");
        var renaming = new Renaming(book, this, name, to);
        foreach (var sheet in book.Sheets)
        {
            // On a sheet that has a name of its own alike, formulas mean that one.
            renaming.On = sheet;
            SheetEdits.Sheets(book, [sheet], renaming);
        }
        foreach (var each in names.ToArray())
        {
            renaming.On = each.Sheet;
            SheetEdits.Names(book, [each], renaming);
        }
        renaming.On = null;
        SheetEdits.Charts(book, renaming);
        index.Remove((name.Name, name.Sheet));
        name.Name = to;
        index[(to, name.Sheet)] = name;
        book.NamesChanged();
    }

    /// <summary>Puts a name's new name into formulas.</summary>
    sealed class Renaming(Workbook book, DefinedNames names, DefinedName name, string to) : BookRewriter
    {
        public override bool Concerns(string text) => text.Contains(name.Name, StringComparison.OrdinalIgnoreCase);

        /// <summary>The sheet of the formula; null for one of no sheet.</summary>
        public Worksheet? On;

        protected override Node Reference(RefNode node) => node;

        protected override Node Named(NameNode node)
        {
            if (!string.Equals(node.Name, name.Name, StringComparison.OrdinalIgnoreCase) || node.Sheet is { Book: not null } or { Last: not null })
                return node;
            var sheet = node.Sheet is { First: { } first } ? book.Sheet(first) : On;
            return names.Find(node.Name, sheet) == name ? new NameNode(node.Sheet, to) { Space = node.Space } : node;
        }
    }
}
