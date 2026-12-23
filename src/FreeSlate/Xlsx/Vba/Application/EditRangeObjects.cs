using FreeSlate.Opc;
using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>AllowEditRanges: the cells users may change although the sheet is protected (<see cref="Worksheet.EditableRanges"/>).</summary>
sealed class AllowEditRangesObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<AllowEditRangesObject>("AllowEditRanges", t =>
    {
        t.Collection("AllowEditRange", o => o.Sheet.EditableRanges.Count, (o, index) =>
            ArgumentReading.Place(index, o.Sheet.EditableRanges.Count, i => o.Sheet.EditableRanges[i].Title) is >= 0 and var place ? new AllowEditRangeObject(o.Sheet, o.Sheet.EditableRanges[place]) : throw ExcelErrors.CannotGet("Item", "AllowEditRanges"));
        // A title that is in use or empty is refused, and so is all while the sheet is protected (measured).
        t.Method("Add(Title As String, Range As Range, [Password]) As AllowEditRange", (o, a) =>
            new AllowEditRangeObject(o.Sheet, o.Sheet.EditableRanges.Add(a[0].ToText(), o.AreasOf(a.Range(1)), a.Text(2))));
    });

    public override VbaType Type => Described;

    /// <summary>The areas of a range, which has to lie on the sheet.</summary>
    internal IReadOnlyList<RangeRef> AreasOf(RangeObject range) => range.Sheet == Sheet ? range.Areas : throw ExcelErrors.Failed();
}

/// <summary>One of them, by its title.</summary>
sealed class AllowEditRangeObject(Worksheet sheet, EditableRange own) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<AllowEditRangeObject>("AllowEditRange", t =>
    {
        t.Property("Title As String", o => o.Own.Title, (o, value) => o.Own.Title = value.ToText());
        t.Get("Range As Range", o => o.Own.Ranges is { Count: > 0 } cells ? new RangeObject(o.Sheet, [.. cells]) : throw ExcelErrors.CannotGet("Range", "AllowEditRange"));
        t.Set("Range As Range", (o, a, value) => o.Own.Ranges = value.AsObject is RangeObject range ? new AllowEditRangesObject(o.Sheet).AreasOf(range) : throw ExcelErrors.Mismatch());
        t.Method("ChangePassword(Password As String)", (o, a) => o.Own.ChangePassword(a[0].ToText()));
        t.Method("Delete", o => o.Own.Delete());
        t.Method("Unprotect([Password])", (o, a) =>
        {
            try
            {
                o.Own.Unlock(a.Text(0));
            }
            catch (PasswordException)
            {
                throw ExcelErrors.Failed("The password is not the one of the range.");
            }
        });
        t.Get("Users As UserAccessList", o => new UserAccessListObject(o.Sheet));
    });

    EditableRange Own => Exists ? own : throw ExcelErrors.Gone();

    public override VbaType Type => Described;
}

/// <summary>The users of a network who need no password: nobody knows any here.</summary>
sealed class UserAccessListObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<UserAccessListObject>("UserAccessList", t =>
    {
        t.Collection("UserAccess", _ => 0, (_, _) => throw ExcelErrors.CannotGet("Item", "UserAccessList"));
        t.Method("DeleteAll", _ => { });
        t.Harmless("Count, DeleteAll");
        t.Unsupported("Add(Name As String, AllowEdit As Boolean) As UserAccess", "needs a network that knows its users");
    });

    public override VbaType Type => Described;
}
