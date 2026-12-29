using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;

namespace FreeSlate;

// The workbook's window: the sheet in front, the tabs; and the protection of its structure.
public sealed partial class Workbook
{
    XElement? WindowElement
    {
        get
        {
            var root = markup.Root!;
            return root.Element(root.Name.Namespace + "bookViews")?.Element(root.Name.Namespace + "workbookView");
        }
    }

    /// <summary>Whether the workbook's part says something else than its file: its window, its protection or how it calculates.</summary>
    bool partChanged;

    XElement EnsureWindow()
    {
        partChanged = true;
        var root = markup.Root!;
        var main = root.Name.Namespace;
        var views = root.Element(main + "bookViews");
        if (views == null)
        {
            // The views stand before the list of sheets.
            views = new XElement(main + "bookViews");
            if (root.Element(main + "sheets") is { } list)
                list.AddBeforeSelf(views);
            else
                root.Add(views);
        }
        var view = views.Element(main + "workbookView");
        if (view == null)
            views.Add(view = new XElement(main + "workbookView"));
        return view;
    }

    /// <summary>The sheet in front, which the workbook's window shows; of several windows the one that is in front itself (<see cref="FrontWindow"/>). A hidden sheet cannot be.</summary>
    public Worksheet ActiveSheet
    {
        get => FrontOf(FrontWindow);
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            Check(value);
            if (value.Visibility != SheetVisibility.Visible)
                throw new InvalidOperationException("A hidden sheet cannot be in front.");
            ToFront(value);
        }
    }

    /// <summary>The sheet in front in the first of the windows.</summary>
    Worksheet FirstFront
    {
        get
        {
            if (sheetEntries != null && activeSheet != null && sheets.Contains(activeSheet))
                return activeSheet;
            var front = (int)(SheetSections.Number(WindowElement, "activeTab") ?? 0);
            return (uint)front < (uint)sheets.Count ? sheets[front] : sheets[0];
        }
    }

    /// <summary>Puts a sheet in front, whether its tab shows or not: a macro can activate a hidden sheet, which a user cannot (measured).</summary>
    internal void ToFront(Worksheet sheet, IReadOnlyList<Worksheet>? selected = null) => ToFront(FrontWindow, sheet, selected);

    void ToFirst(Worksheet sheet, IReadOnlyList<Worksheet>? selected = null) => Quietly(() =>
    {
        var index = sheets.IndexOf(sheet);
        EnsureWindow().SetAttributeValue("activeTab", index == 0 ? null : index.ToString(CultureInfo.InvariantCulture));
        if (sheetEntries != null)
            activeSheet = sheet;
        // Each sheet says of itself whether its tab is selected: of several selected Excel would change all at once.
        foreach (var other in sheets)
            other.SelectTab(other == sheet || selected != null && selected.Contains(other), 0);
        Touched();
    });

    /// <summary>Shows or hides a sheet.</summary>
    internal void Show(Worksheet sheet, SheetVisibility visibility)
    {
        CheckStructure();
        var front = FirstFront;
        if (visibility != SheetVisibility.Visible && sheet.Visibility == SheetVisibility.Visible && sheets.Count(s => s.Visibility == SheetVisibility.Visible) == 1)
            throw new InvalidOperationException("A workbook must keep at least one visible sheet.");
        SheetsChanging();
        var seen = visibility == SheetVisibility.Visible ? [] : FrontedBy(sheet).Where(w => w > 0).ToList();
        sheet.Shown(visibility);
        sheetsChanged = true;
        foreach (var window in seen)
            ToFront(window, Seen(sheets.IndexOf(sheet)));
        if (visibility != SheetVisibility.Visible && front == sheet)
            ToFirst(sheets.Skip(sheets.IndexOf(sheet)).FirstOrDefault(s => s.Visibility == SheetVisibility.Visible) ?? sheets.Last(s => s.Visibility == SheetVisibility.Visible));
        Edited();
    }

    /// <summary>Whether the window shows the tabs of the sheets.</summary>
    public bool TabsShown
    {
        get => SheetSections.Flag(WindowElement, "showSheetTabs", true);
        set
        {
            SheetSections.Flag(EnsureWindow(), "showSheetTabs", value, true);
            Touched();
        }
    }

    /// <summary>The part of the window's lower edge the tabs take beside the scroll bar, 0 to 1 (0.6 at first).</summary>
    public double TabRatio
    {
        get => (SheetSections.Number(WindowElement, "tabRatio") ?? 600) / 1000;
        set
        {
            if (!(value >= 0 && value <= 1))
                throw new ArgumentOutOfRangeException(nameof(value), value, "The tabs take 0 to 1 of the window's edge.");
            var ratio = (int)Math.Round(value * 1000);
            EnsureWindow().SetAttributeValue("tabRatio", ratio == 600 ? null : ratio);
            Touched();
        }
    }

    // ---------------------------------------------------------------- protection

    XElement? ProtectionElement
    {
        get
        {
            var root = markup.Root!;
            return root.Element(root.Name.Namespace + "workbookProtection");
        }
    }

    /// <summary>Whether the workbook's structure is protected: its sheets cannot be added, deleted, renamed, moved, copied, hidden or shown.</summary>
    public bool IsProtected => SheetSections.Flag(ProtectionElement, "lockStructure", false);

    /// <summary>
    /// Protects the workbook's structure: its sheets cannot be added, deleted, renamed, moved, copied, hidden or shown.
    /// A password is asked for to take the protection away; it does not encrypt the file.
    /// </summary>
    public void Protect(string? password = null)
    {
        if (ProtectionElement is { } there && Passwords.Has(there, "workbook") || IsProtected && Key != null)
            throw new InvalidOperationException("The workbook is protected with a password already.");
        Refusals.Unshared(this);
        ProtectionElement?.Remove();
        Key = null;
        var made = MadeProtection();
        if (!string.IsNullOrEmpty(password))
            Passwords.Write(made, password, "workbook", "workbookAlgorithmName", "workbookHashValue", "workbookSaltValue", "workbookSpinCount");
        made.SetAttributeValue("lockStructure", "1");
        partChanged = true;
        Touched();
    }

    /// <summary>What an OpenDocument file says of the password of the workbook's structure. It counts only while the structure is protected.</summary>
    internal Xlsx.Ods.OdsKey? Key { get; set; }

    /// <summary>A new element of the workbook's protection in the schema's place: before the views and the sheets.</summary>
    XElement MadeProtection()
    {
        var root = markup.Root!;
        var main = root.Name.Namespace;
        var made = new XElement(main + "workbookProtection");
        if ((root.Element(main + "bookViews") ?? root.Element(main + "sheets")) is { } after)
            after.AddBeforeSelf(made);
        else
            root.Add(made);
        return made;
    }

    /// <summary>Takes the protection of the workbook's structure away; one with a password asks for it.</summary>
    /// <exception cref="Opc.PasswordException">The protection needs a password, or the password is wrong.</exception>
    public void Unprotect(string? password = null)
    {
        if (ProtectionElement is not { } protection)
            return;
        Refusals.Unshared(this);
        if (IsProtected && !Passwords.Has(protection, "workbook"))
            Key?.Check(password);
        Passwords.Check(protection, password, "workbook", "workbookAlgorithmName", "workbookHashValue", "workbookSaltValue", "workbookSpinCount");
        protection.Remove();
        partChanged = true;
        Touched();
    }

    // ---------------------------------------------------------------- named styles

    /// <summary>
    /// Adds a named style: Normal, or the format of a cell where one is given, with a change made. The parts say what it
    /// gives cells (everything unless said otherwise). A workbook has one style of a name.
    /// </summary>
    public void AddNamedStyle(string name, FreeSlate.Xlsx.Styles.FormatChange look, FreeSlate.Xlsx.Styles.FormatParts parts = FreeSlate.Xlsx.Styles.FormatParts.All, (Worksheet Sheet, int Row, int Column)? like = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentNullException.ThrowIfNull(look);
        look.Check();
        if (name.Length > 255)
            throw new ArgumentException("The name of a style has no more than 255 characters.", nameof(name));
        if (Styles.FindNamedStyle(name) != null)
            throw new InvalidOperationException($"The workbook has a style {name} already.");
        Styles.AddNamedStyle(name, look, like is { } cell ? cell.Sheet.FormatIndex(cell.Row, cell.Column) : -1, parts);
        Touched();
    }

    /// <summary>Changes a named style, or one of Excel's own the workbook gets now; the cells that have it follow in every part they were not given themselves.</summary>
    public void ChangeNamedStyle(string name, FreeSlate.Xlsx.Styles.FormatChange change) => ChangeNamedStyle(name, change, true);

    /// <inheritdoc cref="ChangeNamedStyle(string, FreeSlate.Xlsx.Styles.FormatChange)"/>
    /// <param name="including">Whether the style includes the parts changed from now on; else those it does not include change for itself alone.</param>
    internal void ChangeNamedStyle(string name, FreeSlate.Xlsx.Styles.FormatChange change, bool including)
    {
        ArgumentNullException.ThrowIfNull(name);
        ArgumentNullException.ThrowIfNull(change);
        change.Check();
        var style = Styles.EnsureNamedStyle(name, Culture) ?? throw new ArgumentException($"The workbook has no style {name}.", nameof(name));
        // The widths of columns count in digits of Normal's font, and every row is as high as a line of it at least.
        var (had, sizes) = (DefaultDigit, style.BuiltinId == 0 && (change.Parts & FreeSlate.Xlsx.Styles.FormatParts.Font) != 0);
        if (sizes)
            Hold();
        Styles.ChangeNamedStyle(style, change, including);
        if (sizes)
            Refont(had);
        if ((change.Parts & FreeSlate.Xlsx.Styles.FormatParts.Number) != 0)
            RoundAll();
        Touched();
    }

    /// <summary>The pixels of a digit of Normal's font, in which columns count.</summary>
    internal int DefaultDigit => TextMeasurer.Font(Styles.DefaultFont.Name, Styles.DefaultFont.Family, Styles.DefaultFont.Size, Styles.DefaultFont.Bold, Styles.DefaultFont.Italic).DigitWidth;

    void Refont(int had)
    {
        foreach (var sheet in sheets)
            sheet.Refont(had);
    }

    /// <summary>
    /// Takes a number format away (Format Cells, Custom, Delete): what has it shows as General does then. A code nothing has is no mistake (measured).
    /// </summary>
    /// <param name="code">The format as cells tell it ("0.0\" kg\"").</param>
    /// <exception cref="InvalidOperationException">It is one of Excel's own, which stay.</exception>
    public void DeleteNumberFormat(string code)
    {
        ArgumentNullException.ThrowIfNull(code);
        if (FreeSlate.Xlsx.Formats.NumberFormat.BuiltInId(code) >= 0)
            throw new InvalidOperationException($"The number format {code} is one of Excel's own.");
        foreach (var known in new[] { code, FreeSlate.Xlsx.Formats.NumberFormat.Filed(code) }.Distinct())
            Styles.ForgetNumberFormat(known);
        RoundAll();
        Touched();
    }

    /// <summary>Takes a named style away; the cells that have it get Normal. Normal itself stays.</summary>
    public void DeleteNamedStyle(string name)
    {
        ArgumentNullException.ThrowIfNull(name);
        var style = Styles.FindNamedStyle(name) ?? throw new ArgumentException($"The workbook has no style {name}.", nameof(name));
        if (style.BuiltinId == 0)
            throw new InvalidOperationException("The style Normal cannot be deleted.");
        Styles.DeleteNamedStyle(style);
        RoundAll();
        Touched();
    }
}
