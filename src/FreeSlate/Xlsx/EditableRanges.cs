using System.Collections;
using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>
/// Cells of a sheet that users may change although the sheet is protected (Review, Allow Edit Ranges): under a title, with a password they have to give first or without one.
/// The object tells what the sheet says of them now; once they are deleted, asking it throws.
/// </summary>
public sealed class EditableRange
{
    readonly Worksheet sheet;
    string title;

    internal EditableRange(Worksheet sheet, string title) => (this.sheet, this.title) = (sheet, title);

    XElement Element => EditableRanges.Find(sheet, title) ?? throw new InvalidOperationException("The sheet has the range no more.");

    /// <summary>The title, of which a sheet has each once, whatever the case of its letters.</summary>
    public string Title
    {
        get => Element is null ? "" : title;
        set
        {
            var known = Element is null ? "" : title;
            if (value.Equals(known, StringComparison.Ordinal))
                return;
            EditableRanges.Refuse(sheet, value, but: known);
            Change(e => e.SetAttributeValue("name", RangeTables.Markup(value)));
            if (sheet.Unlocked.Remove(known))
                sheet.Unlocked.Add(value);
            title = value;
        }
    }

    /// <summary>The cells.</summary>
    public IReadOnlyList<RangeRef> Ranges
    {
        get => EditableRanges.Areas(Element);
        set
        {
            if (value.Count == 0)
                throw new ArgumentException("There are no cells.", nameof(value));
            EditableRanges.Refuse(sheet, null);
            Change(e => e.SetAttributeValue("sqref", SheetMarkup.Sqref(value)));
        }
    }

    /// <summary>Whether users have to give a password before they may change the cells of the protected sheet.</summary>
    public bool HasPassword => Passwords.Has(Element, "");

    /// <summary>Whether a password was given for them (<see cref="Unlock"/>); true where they have none.</summary>
    public bool IsUnlocked => !HasPassword || sheet.Unlocked.Contains(title);

    /// <summary>Gives the cells another password, or none.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public void ChangePassword(string? password)
    {
        EditableRanges.Refuse(sheet, null);
        Change(e => EditableRanges.Lock(e, password));
        sheet.Unlocked.Remove(title);
    }

    /// <summary>Lets users change the cells from now on, until the sheet is protected anew or the workbook is closed: files do not keep it.</summary>
    /// <exception cref="PasswordException">The cells need a password, or it is wrong.</exception>
    public void Unlock(string? password)
    {
        Passwords.Check(Element, password, "", "algorithmName", "hashValue", "saltValue", "spinCount");
        sheet.Unlocked.Add(title);
    }

    /// <summary>Takes the permission away; the cells are protected as the others are.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public void Delete()
    {
        _ = Element;
        EditableRanges.Refuse(sheet, null);
        SheetSections.Change(sheet, EditableRanges.Section, list => EditableRanges.Find(list, title)?.Remove());
        sheet.Unlocked.Remove(title);
    }

    void Change(Action<XElement> change) => SheetSections.Change(sheet, EditableRanges.Section, list => change(EditableRanges.Find(list, title)!));
}

/// <summary>
/// The ranges of a sheet that its users may change although it is protected (<see cref="Worksheet.EditableRanges"/>). They can be made, changed and deleted as long as the sheet is not
/// protected (measured). Which users of a network need no password, which files can say too, is kept and not asked.
/// </summary>
public sealed class EditableRanges : IReadOnlyList<EditableRange>
{
    internal const string Section = "protectedRanges";

    readonly Worksheet sheet;

    internal EditableRanges(Worksheet sheet) => this.sheet = sheet;

    static string TitleOf(XElement element) => XString.Decode((string?)element.Attribute("name") ?? "");

    static IEnumerable<XElement> In(XElement? list) => list?.Elements().Where(e => e.Name.LocalName == "protectedRange") ?? [];

    internal static XElement? Find(XElement? list, string title) => In(list).FirstOrDefault(e => TitleOf(e).Equals(title, StringComparison.OrdinalIgnoreCase));

    internal static XElement? Find(Worksheet sheet, string title) => Find(SheetSections.Find(sheet, Section), title);

    internal static IReadOnlyList<RangeRef> Areas(XElement element) => RangeRef.TryParseList((string?)element.Attribute("sqref") ?? "", out var ranges) ? ranges : [];

    /// <summary>Refuses a change while the sheet is protected, and a title that is in use or empty.</summary>
    internal static void Refuse(Worksheet sheet, string? title, string? but = null)
    {
        RangeEditor.Ready(sheet);
        Refusals.Unshared(sheet.Workbook);
        if (Refusals.ProtectionOf(sheet) != null)
            throw new InvalidOperationException("The ranges users may change cannot be changed while the sheet is protected.");
        if (title == null)
            return;
        if (title.Length is 0 or > 255)
            throw new InvalidOperationException("The title of a range has 1 to 255 characters.");
        if (!title.Equals(but, StringComparison.OrdinalIgnoreCase) && Find(sheet, title) != null)
            throw new InvalidOperationException("The sheet has a range of that title.");
    }

    internal static void Lock(XElement element, string? password)
    {
        foreach (var name in (string[])["password", "algorithmName", "hashValue", "saltValue", "spinCount"])
            element.SetAttributeValue(name, null);
        if (!string.IsNullOrEmpty(password))
            Passwords.Write(element, password, "", "algorithmName", "hashValue", "saltValue", "spinCount");
    }

    List<string> Titles() => [.. In(SheetSections.Find(sheet, Section)).Select(TitleOf)];

    public int Count => Titles().Count;

    public EditableRange this[int index] => Titles() is var all && (uint)index < (uint)all.Count ? new EditableRange(sheet, all[index]) : throw new ArgumentOutOfRangeException(nameof(index), index, "The sheet has no such range.");

    /// <summary>The range of a title, whatever the case of its letters; null where there is none.</summary>
    public EditableRange? this[string title] => Find(sheet, title) is { } element ? new EditableRange(sheet, TitleOf(element)) : null;

    public IEnumerator<EditableRange> GetEnumerator() => Titles().Select(t => new EditableRange(sheet, t)).ToList().GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>Lets users change cells although the sheet is protected.</summary>
    /// <param name="title">What the range is called where the user is asked for its password.</param>
    /// <param name="ranges">The cells.</param>
    /// <param name="password">What users have to give first; nothing where it is left out.</param>
    /// <exception cref="InvalidOperationException">The sheet is protected, or it has a range of that title.</exception>
    public EditableRange Add(string title, IReadOnlyList<RangeRef> ranges, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(title);
        if (ranges.Count == 0)
            throw new ArgumentException("There are no cells.", nameof(ranges));
        Refuse(sheet, title);
        SheetSections.Change(sheet, Section, list =>
        {
            var element = new XElement(list.Name.Namespace + "protectedRange");
            Lock(element, password);
            element.SetAttributeValue("sqref", SheetMarkup.Sqref(ranges));
            element.SetAttributeValue("name", RangeTables.Markup(title));
            list.Add(element);
        });
        return new EditableRange(sheet, title);
    }

    /// <inheritdoc cref="Add(string, IReadOnlyList{RangeRef}, string?)"/>
    public EditableRange Add(string title, string ranges, string? password = null) => Add(title, Worksheet.Ranges(ranges), password);
}

public sealed partial class Worksheet
{
    EditableRanges? editableRanges;

    /// <summary>The cells users may change although the sheet is protected, by title, with or without a password.</summary>
    public EditableRanges EditableRanges => editableRanges ??= new EditableRanges(this);

    /// <summary>The titles of those whose password was given.</summary>
    internal HashSet<string> Unlocked { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The cells of a protected sheet users may change though their formats lock them.</summary>
    List<RangeRef> OpenRanges() =>
        SheetSections.Find(this, EditableRanges.Section) is not { } list ? [] :
            [.. list.Elements().Where(e => !Passwords.Has(e, "") || Unlocked.Contains(XString.Decode((string?)e.Attribute("name") ?? ""))).SelectMany(EditableRanges.Areas)];

    /// <summary>What is left of a range without the cells of some others, as ranges that do not overlap.</summary>
    static List<RangeRef> Rest(RangeRef range, List<RangeRef> taken)
    {
        List<RangeRef> rest = [range];
        foreach (var away in taken)
        {
            var next = new List<RangeRef>();
            foreach (var piece in rest)
            {
                if (piece.Intersect(away) is not { } shared)
                {
                    next.Add(piece);
                    continue;
                }
                if (shared.Row > piece.Row)
                    next.Add(piece with { LastRow = shared.Row - 1 });
                if (shared.LastRow < piece.LastRow)
                    next.Add(piece with { Row = shared.LastRow + 1 });
                if (shared.Column > piece.Column)
                    next.Add(new RangeRef(shared.Row, piece.Column, shared.LastRow, shared.Column - 1));
                if (shared.LastColumn < piece.LastColumn)
                    next.Add(new RangeRef(shared.Row, shared.LastColumn + 1, shared.LastRow, piece.LastColumn));
            }
            rest = next;
        }
        return rest;
    }
}
