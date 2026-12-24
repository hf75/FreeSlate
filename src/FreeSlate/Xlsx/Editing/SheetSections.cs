using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Cells;

namespace FreeSlate.Xlsx.Editing;

/// <summary>Changes of the markup a sheet has beside its cells: one element of the sheet at a time, made where it is missing and taken out where nothing is left to say.</summary>
static class SheetSections
{
    /// <summary>A sheet's element as it is now; null where the sheet has none.</summary>
    public static XElement? Find(Worksheet sheet, string name)
    {
        if (sheet.Kind == SheetKind.Chart)
            return ChartSheetPart.Find(sheet, name);
        sheet.Load();
        return sheet.Sections.Find(s => s.Name == name && s.Markup != null) is { } section ? SheetMarkup.Parse(section.Markup!) : null;
    }

    /// <summary>Changes a sheet's element. One left without attributes and children goes.</summary>
    /// <param name="quiet">Whether the change is of nothing the sheet is calculated or drawn from (its selection).</param>
    public static void Change(Worksheet sheet, string name, Action<XElement> change, bool quiet = false)
    {
        if (sheet.Kind == SheetKind.Chart)
        {
            ChartSheetPart.Change(sheet, name, change);
            return;
        }
        RangeEditor.Ready(sheet);
        var had = sheet.Sections.Exists(s => s.Name == name && s.Markup != null);
        var (section, element) = RangeEditor.Section(sheet, name);
        change(element);
        if (!element.HasElements && !element.Attributes().Any(a => !a.IsNamespaceDeclaration))
            sheet.Sections.Remove(section);
        else
        {
            // The names the element does not use need not be declared in it.
            if (!had)
                element.Attributes().Where(a => a.IsNamespaceDeclaration && a.Name.LocalName == "r" && !element.DescendantsAndSelf().Attributes().Any(b => b.Name.Namespace == a.Value)).Remove();
            section.Markup = element.ToString(SaveOptions.DisableFormatting);
        }
        if (quiet)
        {
            sheet.Changed = true;
            return;
        }
        sheet.MarkupChanged();
        sheet.Touch();
    }

    internal const string X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
    internal const string Xm = "http://schemas.microsoft.com/office/excel/2006/main";

    /// <summary>Changes a list among the sheet's extensions: what Excel 2010 added to a sheet stands there, by the number of its kind.</summary>
    public static void ChangeExtension(Worksheet sheet, string uri, string list, Action<XElement> change) => Change(sheet, "extLst", extensions =>
    {
        var extension = extensions.Elements().FirstOrDefault(e => string.Equals((string?)e.Attribute("uri"), uri, StringComparison.OrdinalIgnoreCase));
        if (extension == null)
            extensions.Add(extension = new XElement(extensions.Name.Namespace + "ext", new XAttribute("uri", uri), new XAttribute(XNamespace.Xmlns + "x14", X14)));
        var element = extension.Elements().FirstOrDefault(e => e.Name.LocalName == list);
        if (element == null)
            extension.Add(element = new XElement(XName.Get(list, X14), new XAttribute(XNamespace.Xmlns + "xm", Xm)));
        change(element);
        if (element.HasElements)
            return;
        element.Remove();
        if (!extension.HasElements)
            extension.Remove();
    });

    /// <summary>A child of an element, put in at its place among the names in order where the element has none.</summary>
    public static XElement Child(XElement element, string name, params string[] order)
    {
        if (element.Elements().FirstOrDefault(e => e.Name.LocalName == name) is { } child)
            return child;
        child = new XElement(element.Name.Namespace + name);
        var rank = Array.IndexOf(order, name);
        if (element.Elements().LastOrDefault(e => Array.IndexOf(order, e.Name.LocalName) is >= 0 and var at && at < rank) is { } before)
            before.AddAfterSelf(child);
        else
            element.AddFirst(child);
        return child;
    }

    /// <summary>Sets an attribute that says yes or no; one that says what the format takes for granted goes.</summary>
    public static void Flag(XElement element, string name, bool value, bool usual) => element.SetAttributeValue(name, value == usual ? null : value ? "1" : "0");

    public static bool Flag(XElement? element, string name, bool usual) => (string?)element?.Attribute(name) is { } text ? text is "1" or "true" or "on" : usual;

    public static double? Number(XElement? element, string name) =>
        double.TryParse((string?)element?.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ? value : null;

    /// <summary>The attributes a sheet's element for its format must have (sheetFormatPr) with one changed.</summary>
    public static void Defaults(Worksheet sheet, Action<XElement> change) => Change(sheet, "sheetFormatPr", element =>
    {
        // A sheet that says nothing about its format has columns as wide as the user's Excel gives new sheets, which it has to say then.
        if (!element.Attributes().Any(a => !a.IsNamespaceDeclaration) && sheet.Workbook.Culture.Words.ColumnDigits is not 8 and var digits)
            element.SetAttributeValue("baseColWidth", digits.ToString(CultureInfo.InvariantCulture));
        change(element);
        if (element.Attribute("defaultRowHeight") == null)
            element.SetAttributeValue("defaultRowHeight", "15");
    });

    /// <summary>Writes how deep the outlines of a sheet's rows and columns go, which the sheet says beside them.</summary>
    public static void OutlineDepth(Worksheet sheet, bool rows)
    {
        var depth = 0;
        if (rows)
        {
            for (var r = 0; r < sheet.Cells.RowCount; r++)
                depth = Math.Max(depth, sheet.Cells.Row(r)?.OutlineLevel ?? 0);
        }
        else
            depth = ColumnList.Read(sheet).Runs.Select(r => r.Look.Level).DefaultIfEmpty(0).Max();
        var name = rows ? "outlineLevelRow" : "outlineLevelCol";
        if ((Number(Find(sheet, "sheetFormatPr"), name) ?? 0) != depth)
            Defaults(sheet, e => e.SetAttributeValue(name, depth == 0 ? null : depth.ToString(CultureInfo.InvariantCulture)));
    }
}

/// <summary>What a sheet says about a column: a width of its own (in digits of the default font, its margins included), the format of its cells, whether it is hidden, and its place in the outline.</summary>
readonly record struct ColumnLook(double? Width, bool Custom, int Style, bool Hidden, int Level, bool Collapsed, bool BestFit, bool Phonetic)
{
    public bool IsDefault => this == default || this == new ColumnLook(Width, false, 0, false, 0, false, false, false);
}

/// <summary>A sheet's runs of columns, to be changed: split where a change begins and ends, and written with neighbours that say the same in one.</summary>
sealed class ColumnList
{
    readonly Worksheet sheet;

    public List<(int First, int Last, ColumnLook Look)> Runs { get; private set; } = [];

    ColumnList(Worksheet sheet) => this.sheet = sheet;

    public static ColumnList Read(Worksheet sheet)
    {
        var list = new ColumnList(sheet);
        if (SheetSections.Find(sheet, "cols") is { } cols)
        {
            foreach (var col in cols.Elements().Where(e => e.Name.LocalName == "col"))
            {
                var first = (int)(SheetSections.Number(col, "min") ?? 1) - 1;
                var last = Math.Min((int)(SheetSections.Number(col, "max") ?? first + 1) - 1, Grid.Columns - 1);
                if (first < 0 || last < first)
                    continue;
                list.Runs.Add((first, last, new ColumnLook(SheetSections.Number(col, "width"), SheetSections.Flag(col, "customWidth", false), (int)(SheetSections.Number(col, "style") ?? 0),
                    SheetSections.Flag(col, "hidden", false), (int)(SheetSections.Number(col, "outlineLevel") ?? 0), SheetSections.Flag(col, "collapsed", false),
                    SheetSections.Flag(col, "bestFit", false), SheetSections.Flag(col, "phonetic", false))));
            }
        }
        list.Runs.Sort((a, b) => a.First.CompareTo(b.First));
        return list;
    }

    public ColumnLook this[int column] => Runs.Find(r => column >= r.First && column <= r.Last).Look;

    /// <summary>Changes what the sheet says about the columns from one to another.</summary>
    public void Change(int first, int last, Func<ColumnLook, ColumnLook> change)
    {
        var made = new List<(int First, int Last, ColumnLook Look)>();
        var next = first;
        foreach (var (from, to, look) in Runs)
        {
            if (to < first || from > last)
            {
                if (from > last && next <= last)
                {
                    made.Add((next, last, change(default)));
                    next = last + 1;
                }
                made.Add((from, to, look));
                continue;
            }
            if (from < first)
                made.Add((from, first - 1, look));
            var (begin, end) = (Math.Max(from, first), Math.Min(to, last));
            if (begin > next)
                made.Add((next, begin - 1, change(default)));
            if (begin <= end && begin >= next)
            {
                made.Add((begin, end, change(look)));
                next = end + 1;
            }
            if (to > last)
                made.Add((last + 1, to, look));
        }
        if (next <= last)
            made.Add((next, last, change(default)));
        made.Sort((a, b) => a.First.CompareTo(b.First));
        Runs = made;
    }

    /// <summary>Writes the runs into the sheet's markup.</summary>
    public void Write()
    {
        var joined = new List<(int First, int Last, ColumnLook Look)>();
        foreach (var run in Runs)
        {
            if (run.Look.IsDefault)
                continue;
            if (joined.Count > 0 && joined[^1] is var before && before.Last + 1 == run.First && before.Look == run.Look)
                joined[^1] = (before.First, run.Last, run.Look);
            else
                joined.Add(run);
        }
        Runs = joined;
        var usual = sheet.DefaultWidth;
        SheetSections.Change(sheet, "cols", cols =>
        {
            cols.Elements().Remove();
            foreach (var (first, last, look) in joined)
            {
                var col = new XElement(cols.Name.Namespace + "col");
                void Set(string name, object? value) => col.SetAttributeValue(name, value);
                Set("min", first + 1);
                Set("max", last + 1);
                Set("width", (look.Width ?? usual).ToString("R", CultureInfo.InvariantCulture));
                Set("style", look.Style != 0 ? look.Style : null);
                Set("hidden", look.Hidden ? "1" : null);
                Set("bestFit", look.BestFit ? "1" : null);
                Set("customWidth", look.Custom ? "1" : null);
                Set("phonetic", look.Phonetic ? "1" : null);
                Set("outlineLevel", look.Level != 0 ? look.Level : null);
                Set("collapsed", look.Collapsed ? "1" : null);
                cols.Add(col);
            }
        });
    }
}
