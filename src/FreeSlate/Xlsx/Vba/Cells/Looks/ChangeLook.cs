using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;

namespace FreeSlate.Xlsx.Vba;

/// <summary>
/// A look that says only what it changes: of a rule of conditional formatting, of an element of a table's style, of the color a sort or a filter looks for. What it does not say is Null to
/// macros.
/// </summary>
/// <param name="book">The workbook whose colors count.</param>
/// <param name="owner">The object whose look it is.</param>
/// <param name="get">Gives what is said now.</param>
/// <param name="set">Takes the whole of what is said, the new with the old.</param>
sealed class ChangeLook(Workbook book, VbaObject owner, Func<FormatChange> get, Action<FormatChange> set) : LookTarget(book, owner)
{
    public override IEnumerable<Formatting> Looks => [new Formatting(get())];

    public override void Change(Func<Formatting, FormatChange> change)
    {
        var now = get();
        set(CellPattern.Merge(now, change(new Formatting(now))));
    }

    public override void Forget(string property)
    {
        var now = get();
        var left = CellPattern.Without(now, property);
        if (left != now)
            set(left);
    }
}
