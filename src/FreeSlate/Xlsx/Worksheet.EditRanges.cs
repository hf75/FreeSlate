using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>
/// Cells that may be changed while their sheet is protected, though their formats lock them, under a title: what Excel lists as "Allow Edit Ranges". Those of a range with a password may only
/// be once <see cref="Unlock"/> was given it.
/// </summary>
public sealed class EditRange
{
    readonly Worksheet sheet;
    string title;

    internal EditRange(Worksheet sheet, string title) => (this.sheet, this.title) = (sheet, title);

    /// <summary>The range's title, which no other of the sheet has. Capitals count as small letters.</summary>
    /// <exception cref="InvalidOperationException">Another range has the title, or the sheet is protected.</exception>
    public string Title
    {
        get => title;
        set
        {
            sheet.CheckTitle(value, title);
            var opened = sheet.OpenedRanges.Remove(title);
            Change(range => range.SetAttributeValue("name", RangeTables.Markup(value)));
            title = value;
            if (opened)
                sheet.OpenedRanges.Add(value);
        }
    }

    /// <summary>The cells.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public IReadOnlyList<RangeRef> Cells
    {
        get => Worksheet.Areas(Element);
        set
        {
            sheet.CheckAreas(value);
            Change(range => range.SetAttributeValue("sqref", SheetMarkup.Sqref(value)));
        }
    }

    /// <summary>Whether a password is asked for before the cells can be changed.</summary>
    public bool HasPassword => Passwords.Has(Element, "");

    /// <summary>Gives the range another password, or with null none.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public void SetPassword(string? password)
    {
        Change(range => Worksheet.WritePassword(range, password));
        sheet.OpenedRanges.Remove(title);
    }

    /// <summary>Lets the cells be changed until the workbook is closed; no file says it.</summary>
    /// <exception cref="PasswordException">The range needs a password, or the password is wrong.</exception>
    public void Unlock(string? password = null)
    {
        Passwords.Check(Element, password, "", "algorithmName", "hashValue", "saltValue", "spinCount");
        sheet.OpenedRanges.Add(title);
    }

    /// <summary>Takes the range out of the list; its cells stay as they are.</summary>
    /// <exception cref="InvalidOperationException">The sheet is protected.</exception>
    public void Delete()
    {
        Change(range => range.Remove());
        sheet.OpenedRanges.Remove(title);
    }

    XElement Element => sheet.EditRangeElements(SheetSections.Find(sheet, Worksheet.EditRangesSection)).FirstOrDefault(Is) ?? throw new InvalidOperationException($"The sheet has no range {title} any more.");

    bool Is(XElement range) => string.Equals(Worksheet.TitleOf(range), title, StringComparison.OrdinalIgnoreCase);

    void Change(Action<XElement> change)
    {
        _ = Element;
        sheet.CheckUnprotected();
        SheetSections.Change(sheet, Worksheet.EditRangesSection, all => change(sheet.EditRangeElements(all).First(Is)));
    }

    public override string ToString() => title;
}

// Ranges that stay open on a protected sheet.
public sealed partial class Worksheet
{
    internal const string EditRangesSection = "protectedRanges";

    /// <summary>The titles of the ranges whose password was given.</summary>
    internal HashSet<string> OpenedRanges { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>The ranges whose cells may be changed while the sheet is protected, though they are locked.</summary>
    public IReadOnlyList<EditRange> EditRanges => [.. EditRangeElements(SheetSections.Find(this, EditRangesSection)).Select(e => new EditRange(this, TitleOf(e)))];

    /// <summary>Lets users change some cells while the sheet is protected, though they are locked.</summary>
    /// <param name="title">What the range is called: a title no other of the sheet has.</param>
    /// <param name="cells">Its cells.</param>
    /// <param name="password">What <see cref="EditRange.Unlock"/> has to be given before they can be changed; null for nothing.</param>
    /// <exception cref="InvalidOperationException">Another range has the title, or the sheet is protected.</exception>
    public EditRange AddEditRange(string title, IReadOnlyList<RangeRef> cells, string? password = null)
    {
        CheckTitle(title, null);
        CheckAreas(cells);
        CheckUnprotected();
        SheetSections.Change(this, EditRangesSection, all =>
        {
            var range = new XElement(all.Name.Namespace + "protectedRange", new XAttribute("sqref", SheetMarkup.Sqref(cells)), new XAttribute("name", RangeTables.Markup(title)));
            WritePassword(range, password);
            all.Add(range);
        });
        OpenedRanges.Remove(title);
        return new EditRange(this, title);
    }

    /// <inheritdoc cref="AddEditRange(string, IReadOnlyList{RangeRef}, string?)"/>
    public EditRange AddEditRange(string title, string cells, string? password = null) => AddEditRange(title, Ranges(cells), password);

    internal IEnumerable<XElement> EditRangeElements(XElement? all) => all?.Elements().Where(e => e.Name.LocalName == "protectedRange" && TitleOf(e).Length > 0 && Areas(e).Count > 0) ?? [];

    internal static string TitleOf(XElement range) => (string?)range.Attribute("name") is { } name ? XString.Decode(name) : "";

    /// <summary>The cells of an element that lists them in its sqref; what is no range is left out.</summary>
    internal static List<RangeRef> Areas(XElement range)
    {
        var areas = new List<RangeRef>();
        foreach (var text in ((string?)range.Attribute("sqref") ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (RangeRef.TryParse(text, out var area))
                areas.Add(area);
        }
        return areas;
    }

    internal static void WritePassword(XElement range, string? password)
    {
        foreach (var name in new[] { "password", "algorithmName", "hashValue", "saltValue", "spinCount" })
            range.SetAttributeValue(name, null);
        if (!string.IsNullOrEmpty(password))
            Passwords.Write(range, password, "", "algorithmName", "hashValue", "saltValue", "spinCount");
    }

    internal void CheckTitle(string title, string? own)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(title);
        if (title.Length > 255)
            throw new ArgumentException("The title of a range has at most 255 characters.", nameof(title));
        if (!string.Equals(title, own, StringComparison.OrdinalIgnoreCase) && EditRangeElements(SheetSections.Find(this, EditRangesSection)).Any(e => string.Equals(TitleOf(e), title, StringComparison.OrdinalIgnoreCase)))
            throw new InvalidOperationException($"The sheet has a range {title} already.");
    }

    internal void CheckAreas(IReadOnlyList<RangeRef> cells)
    {
        ArgumentNullException.ThrowIfNull(cells);
        if (cells.Count == 0)
            throw new ArgumentException("There are no cells in the range.", nameof(cells));
        foreach (var area in cells)
            Checked(area);
    }

    internal void CheckUnprotected()
    {
        RangeEditor.Ready(this);
        if (Refusals.ProtectionOf(this) != null)
            throw new InvalidOperationException(Refusals.Protected);
    }

    /// <summary>The cells that may be changed though they are locked: those of the ranges without a password, and of those whose password was given.</summary>
    List<RangeRef> OpenCells()
    {
        // Most sheets have none.
        if (!Sections.Exists(s => s.Name == EditRangesSection && s.Markup != null))
            return [];
        return [.. EditRangeElements(SheetSections.Find(this, EditRangesSection)).Where(e => !Passwords.Has(e, "") || OpenedRanges.Contains(TitleOf(e))).SelectMany(Areas)];
    }

    /// <summary>Whether no cell of a range holds a value or a formula.</summary>
    internal bool IsBlank(RangeRef range)
    {
        for (var r = range.Row; r <= range.LastRow; r++)
        {
            for (var c = range.Column; c <= range.LastColumn; c++)
            {
                if (this[r, c].Kind != ValueKind.Empty || HasFormula(r, c))
                    return false;
            }
        }
        return true;
    }

    /// <summary>What of a range does not lie in others.</summary>
    static List<RangeRef> Outside(RangeRef range, List<RangeRef> others)
    {
        List<RangeRef> rest = [range];
        foreach (var other in others)
            rest = [.. rest.SelectMany(r => Pivot.PivotConditions.Without(r, other))];
        return rest;
    }
}
