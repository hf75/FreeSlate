using System.Collections;
using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

/// <summary>
/// A custom view of the workbook (View, Custom Views): what its sheets looked like when the view was made, to be shown
/// again. The object tells what the workbook says of the view now; once the view is deleted, asking it throws.
/// </summary>
public sealed class CustomView
{
    readonly CustomViews views;
    readonly string id;

    internal CustomView(CustomViews views, string id) => (this.views, this.id) = (views, id);

    XElement Element => views.Find(id) ?? throw new InvalidOperationException("The workbook has the view no more.");

    /// <summary>The name; a workbook has one view of a name, whatever the case of its letters.</summary>
    public string Name => XString.Decode((string?)Element.Attribute("name") ?? "");

    /// <summary>Whether the view holds how the sheets print: page, margins, header and footer, page breaks, print area and titles.</summary>
    public bool PrintSettings => SheetSections.Flag(Element, "includePrintSettings", true);

    /// <summary>Whether the view holds which rows and columns are hidden, and the sheets' filters.</summary>
    public bool RowColumnSettings => SheetSections.Flag(Element, "includeHiddenRowCol", true);

    /// <summary>
    /// Shows the view: the sheet in front, which sheets are hidden, and of every sheet its zoom, grid lines and other
    /// looks of the window, its panes, the cell at the top left and the selection; its print settings, hidden rows and
    /// columns and its filter where the view holds them. The filter is applied to what the cells hold now; rows and
    /// columns the view does not hide are shown. Sheets made since the view was stay as they are, and so do the rows,
    /// columns and filter of a protected sheet, and the hidden sheets of a workbook whose structure is protected.
    /// </summary>
    /// <exception cref="InvalidOperationException">The workbook has a table (Excel turns custom views off then).</exception>
    public void Show() => views.Show(Element);

    /// <summary>Takes the view away; the sheets stay as they look.</summary>
    /// <exception cref="InvalidOperationException">The workbook has a table (Excel turns custom views off then).</exception>
    public void Delete() => views.Delete(Element);
}

/// <summary>
/// The custom views of a workbook in the order they were made (measured: scratch files of Excel 16 and
/// tests/corpus/xlsx/questions/make/32-views). The workbook's part lists them, the newest first; every sheet keeps what
/// it looked like in each of them, and hidden names of the sheet hold the ranges, which so follow what is put in and
/// taken out: the hidden rows and columns, the filter's range, the print area and titles.
/// </summary>
public sealed class CustomViews : IReadOnlyList<CustomView>
{
    readonly Workbook book;

    internal CustomViews(Workbook book) => this.book = book;

    static string IdOf(XElement element) => (string?)element.Attribute("guid") ?? "";

    List<XElement> Elements() => [.. book.CustomViewList(false)?.Elements().Where(e => e.Name.LocalName == "customWorkbookView" && Guid.TryParse(IdOf(e), out _)).Reverse() ?? []];

    internal XElement? Find(string id) => Elements().Find(e => IdOf(e) == id);

    XElement? Named(string name) => Elements().Find(e => string.Equals(XString.Decode((string?)e.Attribute("name") ?? ""), name, StringComparison.OrdinalIgnoreCase));

    public int Count => Elements().Count;

    public CustomView this[int index] => Elements() is var all && (uint)index < (uint)all.Count ? new CustomView(this, IdOf(all[index])) : throw new ArgumentOutOfRangeException(nameof(index), index, "The workbook has no such view.");

    /// <summary>The view of a name, whatever the case of its letters; null where the workbook has none.</summary>
    public CustomView? this[string name] => Named(name) is { } element ? new CustomView(this, IdOf(element)) : null;

    public IEnumerator<CustomView> GetEnumerator() => Elements().Select(e => new CustomView(this, IdOf(e))).ToList().GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    /// <summary>A workbook with a table has no custom views in Excel: none can be made, shown or deleted (measured, on whichever sheet the table is).</summary>
    void Refuse()
    {
        if (book.Tables.Any(t => t.Part != null))
            throw new InvalidOperationException("Custom views cannot be used while the workbook has a table.");
    }

    /// <summary>
    /// Keeps what the sheets look like now as a view (Excel's CustomViews.Add). A view that has the name already is
    /// replaced, as Excel's window does after asking.
    /// </summary>
    /// <param name="name">1 to 255 characters; blanks around it are left out.</param>
    /// <param name="printSettings">Whether the view holds how the sheets print.</param>
    /// <param name="rowColumnSettings">Whether the view holds hidden rows, hidden columns and filters.</param>
    /// <exception cref="InvalidOperationException">The workbook has a table (Excel turns custom views off then).</exception>
    public CustomView Add(string name, bool printSettings = true, bool rowColumnSettings = true)
    {
        ArgumentNullException.ThrowIfNull(name);
        name = name.Trim();
        if (name.Length is 0 or > 255)
            throw new ArgumentException("The name of a view has 1 to 255 characters.", nameof(name));
        Refuse();
        if (Named(name) is { } had)
            Delete(had);
        var id = Guid.NewGuid().ToString("B").ToUpperInvariant();
        foreach (var sheet in book.Sheets)
            ViewKeeper.Keep(sheet, id, printSettings, rowColumnSettings);
        var list = book.CustomViewList(true)!;
        var element = new XElement(list.Name.Namespace + "customWorkbookView", new XAttribute("name", RangeTables.Markup(name)), new XAttribute("guid", id));
        SheetSections.Flag(element, "includePrintSettings", printSettings, true);
        SheetSections.Flag(element, "includeHiddenRowCol", rowColumnSettings, true);
        book.KeepWindow(element);
        list.AddFirst(element);
        book.Touched();
        return new CustomView(this, id);
    }

    internal void Delete(XElement element)
    {
        Refuse();
        var id = IdOf(element);
        foreach (var sheet in book.Sheets)
            ViewKeeper.Forget(sheet, id);
        var list = book.CustomViewList(true)!;
        list.Elements().Where(e => IdOf(e) == id).Remove();
        if (!list.HasElements)
            list.Remove();
        book.Touched();
    }

    internal void Show(XElement element)
    {
        Refuse();
        var (id, print, lines) = (IdOf(element), SheetSections.Flag(element, "includePrintSettings", true), SheetSections.Flag(element, "includeHiddenRowCol", true));
        var states = new List<(Worksheet Sheet, SheetVisibility State)>();
        foreach (var sheet in book.Sheets)
        {
            if (ViewKeeper.Show(sheet, id, print, lines) is { } state)
                states.Add((sheet, state));
        }
        // What is shown comes first: one sheet is always to be seen.
        if (!book.IsProtected)
        {
            foreach (var (sheet, state) in states.OrderBy(s => s.State == SheetVisibility.Visible ? 0 : 1))
            {
                if (sheet.Visibility != state && (state == SheetVisibility.Visible || book.Sheets.Any(s => s != sheet && s.Visibility == SheetVisibility.Visible)))
                    sheet.Visibility = state;
            }
        }
        book.ShowWindow(element);
        book.Touched();
    }
}
