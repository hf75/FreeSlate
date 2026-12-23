using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>Which sheets of a workbook a collection has.</summary>
enum SheetGroup
{
    All, Worksheets, Charts, Macros, InternationalMacros, Dialogs,
}

/// <summary>Sheets of a workbook: all of them, those of a kind, or some that were chosen by an array of names.</summary>
sealed class SheetsObject(Workbook book, SheetGroup group, IReadOnlyList<Worksheet>? chosen = null) : BookPart(book)
{
    public static readonly VbaType Described = VbaType.Of<SheetsObject>("Sheets", t =>
    {
        t.Collection("Object", o => o.Members.Count, (o, index) => o.Item(index));
        Meanwhile.Describe(t);
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    /// <summary>The sheets in the order of their tabs.</summary>
    public IReadOnlyList<Worksheet> Members => chosen ?? group switch
    {
        SheetGroup.All => Book.Sheets,
        SheetGroup.Worksheets => [.. Book.Sheets.Where(s => s.Kind == SheetKind.Worksheet)],
        SheetGroup.Charts => [.. Book.Sheets.Where(s => s.Kind == SheetKind.Chart)],
        SheetGroup.Macros => [.. Book.Sheets.Where(s => s.Kind == SheetKind.Macro)],
        SheetGroup.Dialogs => [.. Book.Sheets.Where(s => s.Kind == SheetKind.Dialog)],
        _ => [],
    };

    VbaObject Item(VbaValue index)
    {
        var members = Members;
        if (index.AsArray is not { } many)
            return Excel.ObjectOf(One(index));
        var some = new List<Worksheet>();
        for (var i = 0; i < many.Length; i++)
            some.Add(One(many.ElementAt(i)));
        return new SheetsObject(Book, group, some);

        Worksheet One(VbaValue index) => ArgumentReading.Place(index, members.Count, i => members[i].Name) is >= 0 and var place ? members[place] : throw ExcelErrors.OutOfRange();
    }
}
