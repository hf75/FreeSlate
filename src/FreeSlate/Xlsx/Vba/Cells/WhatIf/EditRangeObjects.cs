using FreeSlate.Vba;

namespace FreeSlate.Xlsx.Vba;

/// <summary>The ranges of a sheet whose cells may be changed while it is protected.</summary>
sealed class EditRangesObject(Worksheet sheet) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<EditRangesObject>("AllowEditRanges", t =>
    {
        t.Method("Add(Title As String, Range As Range, [Password]) As AllowEditRange", (o, a) =>
        {
            // A title there is already raises error 1004, and so does all while the sheet is protected (measured).
            if (a[0].ToText() is not { Length: > 0 } title)
                throw ExcelErrors.MethodFailed("Add", "AllowEditRanges");
            return new EditRangeObject(o.Sheet, o.Sheet.AddEditRange(title, a.Range(1).Areas, a.Text(2)));
        });
        t.Collection("AllowEditRange", o => o.Sheet.EditRanges.Count, (o, index) => o.Find(index));
        t.Inherits(Shared);
    });

    VbaValue Find(VbaValue index)
    {
        var all = Sheet.EditRanges;
        var place = index.IsText ? all.ToList().FindIndex(r => r.Title.Equals(index.ToText(), StringComparison.OrdinalIgnoreCase)) : index.ToInt32() - 1;
        return place >= 0 && place < all.Count ? new EditRangeObject(Sheet, all[place]) : throw ExcelErrors.CannotGet("Item", "AllowEditRanges");
    }

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "AllowEditRanges");

    public override VbaObject? Parent => new ProtectionObject(Sheet);
}

/// <summary>Cells that may be changed while their sheet is protected.</summary>
sealed class EditRangeObject(Worksheet sheet, EditRange range) : SheetPart(sheet)
{
    public static readonly VbaType Described = VbaType.Of<EditRangeObject>("AllowEditRange", t =>
    {
        t.Property("Title As String", o => o.Own.Title, (o, value) => o.Own.Title = value.ToText());
        t.Get("Range As Range", o => new RangeObject(o.Sheet, o.Own.Cells));
        t.Set("Range As Range", (o, _, value) => o.Own.Cells = value.AsObject is RangeObject cells && ReferenceEquals(cells.Sheet, o.Sheet) ? cells.Areas : throw ExcelErrors.CannotSet("Range", "AllowEditRange"));
        t.Method("ChangePassword(Password As String)", (o, a) => o.Own.SetPassword(a[0].ToText()));
        t.Method("Unprotect([Password])", (o, a) => o.Own.Unlock(a.Text(0)));
        t.Method("Delete", o => o.Own.Delete());
        t.Get("Users As UserAccessList", o => new UserAccessListObject(o));
        t.Inherits(Shared);
    });

    /// <exception cref="VbaException">Error 424: the range was taken out of the list.</exception>
    EditRange Own => Sheet.EditRanges.Any(r => r.Title == range.Title) ? range : throw ExcelErrors.Deleted();

    public override VbaType Type => Described;

    public override object Identity => (OriginSheet, "AllowEditRange", range);
}

/// <summary>The users of Windows who need no password for a range: none are kept here.</summary>
sealed class UserAccessListObject(EditRangeObject range) : SheetPart(range.Sheet)
{
    public static readonly VbaType Described = VbaType.Of<UserAccessListObject>("UserAccessList", t =>
    {
        t.Collection("UserAccess", _ => 0, (_, _) => throw ExcelErrors.OutOfRange());
        t.Method("DeleteAll", _ => { });
        t.Refused("Add", "Users of Windows are not known here");
        t.Inherits(Shared);
    });

    public override VbaType Type => Described;

    public override VbaObject? Parent => range;
}
