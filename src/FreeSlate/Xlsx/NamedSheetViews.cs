using System.Collections;
using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Sorting;
using FreeSlate.Xlsx.Strings;

namespace FreeSlate.Xlsx;

public sealed partial class Worksheet
{
    NamedSheetViews? namedViews;

    /// <summary>
    /// The sheet's named views (View, Sheet View): filters and sorts beside those of the sheet, which show it otherwise without
    /// changing it for anyone else.
    /// </summary>
    public NamedSheetViews NamedSheetViews => namedViews ??= new(this);

    /// <summary>The view the sheet is shown in; null while it shows itself.</summary>
    internal EnteredView? EnteredView;

    /// <summary>Where the sheet stands in the file of OpenDocument it was read from; null for all others.</summary>
    internal Ods.OdsOrigin? Origin;
}

/// <summary>The named views of a sheet, in the order of their names (Excel's Worksheet.NamedSheetViews).</summary>
public sealed class NamedSheetViews : IReadOnlyList<NamedSheetView>
{
    internal const string Gone = "The sheet has the view no more.";

    /// <summary>The longest name Excel takes.</summary>
    const int LongestName = 127;

    readonly Worksheet sheet;

    internal NamedSheetViews(Worksheet sheet) => this.sheet = sheet;

    /// <summary>How many views the sheet has, the temporary one not counted.</summary>
    public int Count => NamedViewPart.All(sheet).Count;

    /// <summary>A view by its place, counted from zero.</summary>
    public NamedSheetView this[int index] => new(sheet, NamedViewPart.IdOf(NamedViewPart.All(sheet)[index]));

    /// <summary>A view by its name, whatever the case of its letters; null where the sheet has none of that name.</summary>
    public NamedSheetView? this[string name]
    {
        get
        {
            ArgumentNullException.ThrowIfNull(name);
            return Named(name) is { } view ? new(sheet, NamedViewPart.IdOf(view)) : null;
        }
    }

    /// <summary>The view the sheet is shown in now; null while it is shown as it is itself. A file does not say it: a workbook opens without.</summary>
    public NamedSheetView? Active => sheet.EnteredView is { } entered ? new(sheet, entered.Id) : null;

    /// <summary>
    /// Makes a view that begins with what the sheet itself filters now, by its own filter and by those of its tables (measured),
    /// and does not enter it. Without a name it is called View1, the next View2.
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet has a view of that name, or the name is blank or too long.</exception>
    public NamedSheetView Add(string? name = null)
    {
        Ready();
        if (string.IsNullOrEmpty(name))
        {
            var number = 1;
            do
                name = sheet.Workbook.Culture.Language.NamedViewName + number++.ToString(CultureInfo.InvariantCulture);
            while (Named(name) != null);
        }
        var view = NamedViewPart.Own(sheet);
        view.SetAttributeValue("id", NamedViewPart.NewId());
        view.SetAttributeValue("name", XString.Encode(Checked(name, null)));
        return Add(view);
    }

    /// <summary>
    /// Enters a view that begins as the sheet looks now and lasts until it is left: no file keeps it, unless it is given a name.
    /// </summary>
    public NamedSheetView EnterTemporary()
    {
        Ready();
        var view = sheet.EnteredView is { } entered && NamedViewPart.Find(sheet, entered.Id) is { } present ? new XElement(present) : NamedViewPart.Own(sheet);
        view.SetAttributeValue("id", "");
        view.SetAttributeValue("name", "");
        NamedViewPart.Enter(sheet, "", view.ToString(SaveOptions.DisableFormatting));
        return new(sheet, "");
    }

    /// <summary>
    /// Leaves the view the sheet is shown in: it is shown as it is itself, with the rows hidden that were when the view was
    /// entered. A temporary view is gone then. Does nothing where the sheet is shown in none.
    /// </summary>
    public void Exit() => NamedViewPart.Leave(sheet);

    public IEnumerator<NamedSheetView> GetEnumerator() => NamedViewPart.All(sheet).Select(v => new NamedSheetView(sheet, NamedViewPart.IdOf(v))).GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    XElement? Named(string name) => NamedViewPart.All(sheet).Find(v => string.Equals(NamedViewPart.NameOf(v), name, StringComparison.OrdinalIgnoreCase));

    void Ready()
    {
        if (!sheet.HasCells)
            throw new InvalidOperationException($"{sheet.Name} is no sheet of cells.");
        sheet.Load();
    }

    internal NamedSheetView Add(XElement view)
    {
        NamedViewPart.Change(sheet, root => root.Add(view));
        return new(sheet, NamedViewPart.IdOf(view));
    }

    /// <summary>A name the sheet takes for a view; <paramref name="own"/> is the view that has it already.</summary>
    internal string Checked(string name, string? own)
    {
        if (string.IsNullOrWhiteSpace(name))
            throw new InvalidOperationException("A sheet view needs a name.");
        if (name.Length > LongestName)
            throw new InvalidOperationException($"The name of a sheet view has {LongestName} characters at most.");
        if (Named(name) is { } other && NamedViewPart.IdOf(other) != own)
            throw new InvalidOperationException($"The sheet has a view {NamedViewPart.NameOf(other)} already.");
        return name;
    }

    /// <summary>The name of a copy: "Mine (2)", of that one "Mine (3)" (measured).</summary>
    internal string CopyOf(string name)
    {
        var stem = name;
        if (name.EndsWith(')') && name.LastIndexOf(" (", StringComparison.Ordinal) is > 0 and var at && int.TryParse(name.AsSpan(at + 2, name.Length - at - 3), NumberStyles.None, CultureInfo.InvariantCulture, out _))
            stem = name[..at];
        for (var number = 2; ; number++)
        {
            var copy = $"{stem} ({number.ToString(CultureInfo.InvariantCulture)})";
            if (Named(copy) == null)
                return copy;
        }
    }
}

/// <summary>
/// A named view of a sheet. The object tells what the workbook says of the view now; once the view is deleted, asking it throws.
/// </summary>
public sealed class NamedSheetView
{
    readonly Worksheet sheet;
    string id;

    internal NamedSheetView(Worksheet sheet, string id) => (this.sheet, this.id) = (sheet, id);

    XElement Element => NamedViewPart.Find(sheet, id) ?? throw new InvalidOperationException(NamedSheetViews.Gone);

    /// <summary>
    /// The name; the sheet has one view of a name, whatever the case of its letters. The temporary view has none, and becomes one
    /// that is kept when it is given one.
    /// </summary>
    /// <exception cref="InvalidOperationException">The sheet has a view of that name, or the name is blank or too long.</exception>
    public string Name
    {
        get => NamedViewPart.NameOf(Element);
        set
        {
            ArgumentNullException.ThrowIfNull(value);
            var view = Element;
            var name = sheet.NamedSheetViews.Checked(value, id);
            if (id.Length > 0)
            {
                NamedViewPart.Change(sheet, id, v => v.SetAttributeValue("name", XString.Encode(name)));
                return;
            }
            view.SetAttributeValue("id", NamedViewPart.NewId());
            view.SetAttributeValue("name", XString.Encode(name));
            sheet.NamedSheetViews.Add(view);
            id = NamedViewPart.IdOf(view);
            sheet.EnteredView = sheet.EnteredView! with { Id = id, Markup = null };
        }
    }

    /// <summary>Whether the sheet is shown in this view.</summary>
    public bool IsActive => sheet.EnteredView is { } entered && entered.Id == id;

    /// <summary>What the view says of each filter of the sheet: of its own first, then of those of its tables.</summary>
    public IReadOnlyList<NamedViewFilter> Filters
    {
        get
        {
            sheet.Load();
            var (view, targets) = (Element, NamedViewPart.Targets(sheet));
            return [.. targets.Select(t => new NamedViewFilter(sheet, t, NamedViewPart.Of(view, t, targets)))];
        }
    }

    /// <summary>
    /// Shows the sheet in the view (Excel's Activate): the rows its filters let through are shown and the others hidden, as the
    /// cells are now. From then on filters set, changed and applied again are the view's, and so is a sort of the range of a
    /// filter, which moves no cells: <see cref="NamedViewFilter.Rows"/> tells the order. The sheet itself stays as it was,
    /// is saved so, and is shown so again by <see cref="NamedSheetViews.Exit"/>.
    /// </summary>
    public void Activate()
    {
        sheet.Load();
        var view = Element;
        NamedViewPart.Enter(sheet, id, id.Length == 0 ? view.ToString(SaveOptions.DisableFormatting) : null);
    }

    /// <summary>Makes a copy of the view, called "Mine (2)" where it is given no name, and does not enter it.</summary>
    /// <exception cref="InvalidOperationException">The sheet has a view of that name, or the name is blank or too long.</exception>
    public NamedSheetView Duplicate(string? name = null)
    {
        var views = sheet.NamedSheetViews;
        var copy = new XElement(Element);
        copy.SetAttributeValue("name", XString.Encode(string.IsNullOrEmpty(name) ? views.CopyOf(Name.Length > 0 ? Name : sheet.Workbook.Culture.Language.NamedViewName) : views.Checked(name, null)));
        copy.SetAttributeValue("id", NamedViewPart.NewId());
        return views.Add(copy);
    }

    /// <summary>Takes the view away; a sheet shown in it is shown as it is itself.</summary>
    public void Delete()
    {
        _ = Element;
        if (IsActive)
            NamedViewPart.Leave(sheet);
        if (id.Length > 0)
            NamedViewPart.Change(sheet, root => root.Elements().Where(v => v.Name.LocalName == "namedSheetView" && NamedViewPart.IdOf(v) == id).Remove());
    }
}

/// <summary>What a named view says of a filter of its sheet.</summary>
public sealed class NamedViewFilter
{
    readonly Worksheet sheet;
    readonly NamedViewPart.Target target;
    readonly XElement? own;

    internal NamedViewFilter(Worksheet sheet, NamedViewPart.Target target, XElement? own) => (this.sheet, this.target, this.own) = (sheet, target, own);

    /// <summary>The range of the filter, headers and all.</summary>
    public RangeRef Range => target.Range;

    /// <summary>The table whose filter it is; null for the sheet's own.</summary>
    public Table? Table => target.Table;

    /// <summary>The columns of the sheet the view filters by, counted from zero.</summary>
    public IReadOnlyList<int> Columns => own == null ? [] : [.. NamedViewPart.Columns(own, target).Select(c => target.Range.Column + c)];

    /// <summary>What the view sorts the rows by, the first first.</summary>
    public IReadOnlyList<SortField> Sorts => own == null ? [] : NamedViewPart.Sorts(own, target);

    /// <summary>
    /// The rows the view shows as the cells are now, counted from zero, in the order it sorts them. While the sheet is shown in the
    /// view a <see cref="SheetWindow"/> in the normal mode shows them in the order they had when the view was entered or they were
    /// last filtered or sorted, each row whole, with its own number; pages keep the order of the sheet.
    /// </summary>
    public IReadOnlyList<int> Rows => NamedViewPart.Rows(sheet, own, target);
}
