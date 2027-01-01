using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What macros ask about a workbook that only the application knows: how it was opened, its names in their order, the chart in front.
public sealed partial class ExcelApplication
{
    /// <summary>The kind of file a workbook is, by Excel's number.</summary>
    internal int FormatOf(Workbook book) => Find(book).Format;

    /// <summary>Whether a workbook was opened to be read only.</summary>
    internal bool IsReadOnly(Workbook book) => Find(book).IsReadOnly;

    internal void SetReadOnly(Workbook book, bool value) => Find(book).IsReadOnly = value;

    /// <summary>Whether the file of a workbook needs a password.</summary>
    internal bool HasPassword(Workbook book) => Find(book).HasPassword;

    /// <summary>The password the workbook is saved with next; an empty one saves it without any.</summary>
    internal void SetPassword(Workbook book, string password)
    {
        var known = Find(book);
        (known.Password, known.HasPassword) = (password.Length > 0 ? password : null, password.Length > 0);
        book.Saved = false;
    }

    /// <summary>Whether a workbook is an add-in: it has no window, and Workbooks does not count it.</summary>
    internal bool IsAddIn(Workbook book) => Find(book).IsAddIn;

    internal async ValueTask SetAddInAsync(Workbook book, bool value)
    {
        var known = Find(book);
        if (known.IsAddIn == value)
            return;
        known.IsAddIn = value;
        FunctionsChanged();
        await ShowWindowAsync(book, !value);
    }

    /// <summary>
    /// Gives a workbook a password of one kind of writing: the file asks for it before it lets somebody change it.
    /// </summary>
    internal static void SetWritePassword(Workbook book, string password) => book.ReserveWriting(password.Length > 0 ? password : null);

    // ---- Names

    /// <summary>The names of the workbook looked at last in their order, with what the workbook held then.</summary>
    (Workbook Book, object Stamp, IReadOnlyList<DefinedName> Names)? names;

    /// <summary>
    /// The names of a workbook as Names counts them: by the alphabet, for which neither case nor accents count, signs by their code (measured: _x, a.b, a_b, ab, ähnlich, Alpha, alpha10, alpha2, beta). Of
    /// names alike those of the sheets come first, in the order of the tabs, then the workbook's own (measured too).
    /// </summary>
    internal IReadOnlyList<DefinedName> NamesOf(Workbook book)
    {
        if (names is { } known && known.Book == book && known.Stamp.Equals(book.Stamp))
            return known.Names;
        var ordered = book.Names.Select(n => (Name: n, Key: KeyOf(n))).OrderBy(n => n.Key, StringComparer.Ordinal).ThenBy(n => n.Name.Sheet?.Index ?? int.MaxValue).Select(n => n.Name).ToArray();
        names = (book, book.Stamp, ordered);
        return ordered;

        string KeyOf(DefinedName name)
        {
            // Excel's own names stand where the user's language has them (measured in German: Print_Area, "Druckbereich", before a name with f).
            var text = !name.IsBuiltIn ? name.Name : (name.Name[6..], book.Culture.Language.Name == "de") switch
            {
                ("Print_Area", true) => "Druckbereich",
                ("Print_Titles", true) => "Drucktitel",
                (var own, _) => own,
            };
            var plain = text.Normalize(System.Text.NormalizationForm.FormD);
            return string.Concat(plain.Where(c => System.Globalization.CharUnicodeInfo.GetUnicodeCategory(c) != System.Globalization.UnicodeCategory.NonSpacingMark)).ToLowerInvariant();
        }
    }

    // ---- Charts

    /// <summary>ActiveChart: the chart that is selected on the sheet in front, or the sheet itself where it is one; Nothing for others.</summary>
    internal VbaValue ChartInFront(Workbook? book)
    {
        if (book == null)
            return VbaValue.Nothing;
        VbaObject? chart = null;
        if (book == active)
            FindChart(SelectedObject, ref chart);
        return chart ?? (book.ActiveSheet.Kind == SheetKind.Chart ? ObjectOf(book.ActiveSheet) : VbaValue.Nothing);
    }

    /// <summary>The chart that something selected is or belongs to, by whoever describes charts.</summary>
    static partial void FindChart(VbaObject? selected, ref VbaObject? chart);

    // ---- Projects

    /// <summary>
    /// Whether macros may read and change the projects of macros (VBProject), those of other workbooks among them: off until the program says otherwise, as in Excel, for what writes macros can write
    /// itself into other workbooks.
    /// </summary>
    public bool TrustsProjects { get; set; }

    /// <summary>VBProject: the project of a workbook as an object.</summary>
    internal VbaValue ProjectOf(Workbook book)
    {
        if (!TrustsProjects)
            throw ExcelErrors.Failed("Macros may not work on projects of macros here.");
        VbaObject? project = null;
        MakeProject(book, ref project);
        return project ?? throw ExcelErrors.NotDone("VBProject");
    }

    static partial void MakeProject(Workbook book, ref VbaObject? project);

    /// <summary>Application.VBE: the editor of macros as an object, whose projects are those of the open workbooks; it is refused as they are.</summary>
    internal VbaValue Editor
    {
        get
        {
            if (!TrustsProjects)
                throw ExcelErrors.Failed("Macros may not work on projects of macros here.");
            VbaObject? editor = null;
            MakeEditor(this, ref editor);
            return editor ?? throw ExcelErrors.NotDone("VBE");
        }
    }

    static partial void MakeEditor(ExcelApplication excel, ref VbaObject? editor);

    // ---- Links

    /// <summary>
    /// Goes where a hyperlink leads: to cells or a name of the workbook where it has no address, to a workbook that is open or that the files of the host have, and else to where the host goes (a page
    /// of the web, a mail).
    /// </summary>
    /// <param name="book">The workbook of the link.</param>
    /// <param name="address">The file or the page; empty for a place in the workbook.</param>
    /// <param name="place">The place in it: "Data!B2", a name.</param>
    /// <param name="newWindow">Whether it is wanted in a window of its own.</param>
    /// <exception cref="VbaException">Error 1004: there is no such place, or nobody goes there here.</exception>
    internal async ValueTask FollowAsync(Workbook book, string address, string place, bool newWindow)
    {
        if (address.Length > 0)
        {
            var path = address.Contains("://", StringComparison.Ordinal) || address.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) || Host.Files == null ? null : address;
            if (path != null && book.FileName is { } own && path.IndexOfAny([':', '\\', '/']) != 1 && path is not ['\\' or '/', ..] && own.LastIndexOfAny(['\\', '/']) is > 0 and var end)
                path = own[..(end + 1)] + path;
            if (path != null && !IsText(path) && (opened.Exists(o => string.Equals(o.Book.FileName, path, StringComparison.OrdinalIgnoreCase)) || Host.Files!.Find(path) is { IsFolder: false }))
                book = await OpenAsync(path);
            else if (await Host.Follow(address, place, newWindow))
                return;
            else
                throw ExcelErrors.Failed($"Cannot go to {address}.");
        }
        if (place.Length == 0)
            return;
        var front = book.ActiveSheet is { HasCells: true } sheet ? sheet : book.Sheets.First(s => s.HasCells);
        if (CellsOf(front, place) is not { } cells)
            throw ExcelErrors.Failed($"There is no place {place} in {NameOf(book)}.");
        await ActivateAsync(book);
        await ActivateAsync(cells.Sheet);
        await SelectAsync(cells.Sheet, [.. cells.Areas]);
    }
}
