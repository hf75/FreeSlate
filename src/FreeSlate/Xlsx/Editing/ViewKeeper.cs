using System.Xml.Linq;
using FreeSlate.Opc;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// What a sheet keeps of a custom view, and how it gets it back (<see cref="CustomViews"/>). The looks stand in the
/// sheet's list of views, the newest first. Rows, columns and ranges stand in hidden names of the sheet too, called after
/// the view's id (Z_…_.wvu.Rows, .Cols, .FilterData, .PrintArea, .PrintTitles), and these follow edits where the list does
/// not (measured: with a row and a column put in, the view shows the filter, the hidden column and the print area at
/// their new places, the page breaks and the selection at the old ones).
/// </summary>
static class ViewKeeper
{
    const string Section = "customSheetViews", Entry = "customSheetView";
    const string AreaName = "_xlnm.Print_Area", TitlesName = "_xlnm.Print_Titles";

    /// <summary>What a window shows of a sheet, by the names the sheet's view and a custom view have for it, with what is so without a word.</summary>
    static readonly (string Sheet, string Kept, string Usual)[] Looks =
    [
        ("zoomScale", "scale", "100"), ("colorId", "colorId", "64"), ("showFormulas", "showFormulas", "0"), ("showGridLines", "showGridLines", "1"), ("showRowColHeaders", "showRowCol", "1"),
        ("showOutlineSymbols", "outlineSymbols", "1"), ("showZeros", "zeroValues", "1"), ("view", "view", "normal"), ("showRuler", "showRuler", "1"), ("topLeftCell", "topLeftCell", "A1"),
    ];

    /// <summary>The sections that say how a sheet prints, in the order a view has them.</summary>
    static readonly string[] Printing = ["rowBreaks", "colBreaks", "pageMargins", "printOptions", "pageSetup", "headerFooter"];

    static string Name(string id, string what) => $"Z_{id.Trim('{', '}').Replace('-', '_')}_.wvu.{what}";

    static string? Named(Worksheet sheet, string id, string what) => sheet.Workbook.Names.Find(Name(id, what), sheet) is { Sheet: not null } name ? name.Text : null;

    static void PutName(Worksheet sheet, string id, string what, string? text)
    {
        if (!string.IsNullOrEmpty(text))
            sheet.Workbook.Names.Put(Name(id, what), text, sheet).Hidden = true;
    }

    static string? Plain(string? value) => value switch { "true" => "1", "false" => "0", _ => value };

    // ---------------------------------------------------------------- kept

    public static void Keep(Worksheet sheet, string id, bool print, bool lines)
    {
        var state = sheet.Visibility switch { SheetVisibility.Hidden => "hidden", SheetVisibility.VeryHidden => "veryHidden", _ => null };
        if (!sheet.HasCells)
        {
            ChangeChart(sheet, views => views.AddFirst(new XElement(views.Name.Namespace + Entry, new XAttribute("guid", id), state == null ? null : new XAttribute("state", state))));
            return;
        }
        var main = XNamespace.Get(sheet.MainNamespace);
        var window = SheetSections.Find(sheet, "sheetViews")?.Elements().FirstOrDefault(e => e.Name.LocalName == "sheetView");
        var kept = new XElement(main + Entry, new XAttribute("guid", id));
        foreach (var (name, own, usual) in Looks)
        {
            if (Plain((string?)window?.Attribute(name)) is { } value && value != usual)
                kept.SetAttributeValue(own, value);
        }
        if (window?.Elements().FirstOrDefault(e => e.Name.LocalName == "pane") is { } pane)
            kept.Add(Bare(pane, main));
        if (Worksheet.Selected(window) is { } selection)
            kept.Add(Bare(selection, main));
        if (print)
        {
            foreach (var name in Printing)
            {
                var element = SheetSections.Find(sheet, name);
                if (element == null && name == "pageMargins")
                    element = new XElement(main + name, new XAttribute("left", "0.7"), new XAttribute("right", "0.7"), new XAttribute("top", "0.75"), new XAttribute("bottom", "0.75"), new XAttribute("header", "0.3"), new XAttribute("footer", "0.3"));
                if (element != null)
                    kept.Add(Bare(element, main));
            }
            SheetSections.Flag(kept, "fitToPage", sheet.PageSetup.Fit != null, false);
            var area = sheet.Workbook.Names.Find(AreaName, sheet) is { Sheet: not null } printed ? printed.Text : null;
            SheetSections.Flag(kept, "printArea", area != null, false);
            PutName(sheet, id, "PrintArea", area);
            PutName(sheet, id, "PrintTitles", sheet.Workbook.Names.Find(TitlesName, sheet) is { Sheet: not null } titles ? titles.Text : null);
        }
        if (lines)
        {
            var filter = Filtering.Markup(sheet);
            var filtered = filter?.Elements().Any(e => e.Name.LocalName == "filterColumn") ?? false;
            if (filter != null)
            {
                kept.Add(Bare(filter, main));
                if (Filtering.Range(sheet) is { } range)
                    PutName(sheet, id, "FilterData", sheet.Absolute(range));
            }
            SheetSections.Flag(kept, "filter", filtered, false);
            SheetSections.Flag(kept, "showAutoFilter", filter != null, false);
            // Of the rows of a filter that filters none are kept, also those hidden by hand (measured).
            var rows = HiddenRows(sheet, filtered ? Filtering.Range(sheet) : null);
            var columns = HiddenColumns(sheet);
            SheetSections.Flag(kept, "hiddenRows", rows.Count > 0, false);
            SheetSections.Flag(kept, "hiddenColumns", columns.Count > 0, false);
            PutName(sheet, id, "Rows", string.Join(",", rows.Select(r => sheet.Absolute(new RangeRef(r.First, 0, r.Last, Grid.Columns - 1)))));
            PutName(sheet, id, "Cols", string.Join(",", columns.Select(c => sheet.Absolute(new RangeRef(0, c.First, Grid.Rows - 1, c.Last)))));
        }
        kept.SetAttributeValue("state", state);
        SheetSections.Change(sheet, Section, views => views.AddFirst(kept), quiet: true);
    }

    /// <summary>An element without the relationship it names (a printer's own settings belong to the one that has them) and without ids of revisions.</summary>
    static XElement Bare(XElement element, XNamespace main)
    {
        var copy = new XElement(element);
        copy.DescendantsAndSelf().Attributes().Where(a => a.Name.Namespace != XNamespace.None).Remove();
        foreach (var part in copy.DescendantsAndSelf().Where(e => e.Name.Namespace == element.Name.Namespace))
            part.Name = main + part.Name.LocalName;
        return copy;
    }

    /// <summary>
    /// The rows that are hidden: first those to the sheet's end where all below are, then the others from the top
    /// (measured: Deep!$31:$1048576,Deep!$4:$5).
    /// </summary>
    /// <param name="filter">The range of a filter that hides rows itself: these are not told.</param>
    static List<(int First, int Last)> HiddenRows(Worksheet sheet, RangeRef? filter)
    {
        var count = sheet.Cells.RowCount;
        var runs = Runs(0, count - 1, r => sheet.IsRowHidden(r) && !(filter is { } area && r > area.Row && r <= area.LastRow)).ToList();
        if (sheet.Cells.HidesNew && count < Grid.Rows)
        {
            var first = count;
            if (runs.Count > 0 && runs[^1].Last == count - 1)
            {
                first = runs[^1].First;
                runs.RemoveAt(runs.Count - 1);
            }
            runs.Insert(0, (first, Grid.Rows - 1));
        }
        return runs;
    }

    static List<(int First, int Last)> HiddenColumns(Worksheet sheet)
    {
        var runs = new List<(int First, int Last)>();
        foreach (var (first, last, look) in ColumnList.Read(sheet).Runs)
        {
            if (!look.Hidden && look is not { Custom: true, Width: 0 })
                continue;
            if (runs.Count > 0 && runs[^1].Last == first - 1)
                runs[^1] = (runs[^1].First, last);
            else
                runs.Add((first, last));
        }
        return runs;
    }

    /// <summary>Changes the views a chart sheet keeps: of these, whether it is hidden.</summary>
    static void ChangeChart(Worksheet sheet, Action<XElement> change)
    {
        var package = sheet.Workbook.Package;
        if (sheet.Kind != SheetKind.Chart || sheet.Part == null || !package.Exists(sheet.Part))
            return;
        var document = package.ReadXml(sheet.Part);
        var root = document.Root!;
        var views = root.Elements().FirstOrDefault(e => e.Name.LocalName == Section);
        if (views == null)
        {
            views = new XElement(root.Name.Namespace + Section);
            if (root.Elements().LastOrDefault(e => e.Name.LocalName is "sheetPr" or "sheetViews" or "sheetProtection") is { } before)
                before.AddAfterSelf(views);
            else
                root.AddFirst(views);
        }
        change(views);
        if (!views.HasElements)
            views.Remove();
        package.Replace(sheet.Part, PackageParts.Bytes(document));
    }

    // ---------------------------------------------------------------- forgotten

    public static void Forget(Worksheet sheet, string id)
    {
        void Drop(XElement views) => views.Elements().Where(e => (string?)e.Attribute("guid") == id).Remove();
        if (!sheet.HasCells)
        {
            ChangeChart(sheet, Drop);
            return;
        }
        if (Find(sheet, id) != null)
            SheetSections.Change(sheet, Section, Drop, quiet: true);
        foreach (var what in new[] { "Rows", "Cols", "FilterData", "PrintArea", "PrintTitles" })
            sheet.Workbook.Names.Remove(Name(id, what), sheet);
    }

    static XElement? Find(Worksheet sheet, string id) => SheetSections.Find(sheet, Section)?.Elements().FirstOrDefault(e => (string?)e.Attribute("guid") == id);

    // ---------------------------------------------------------------- shown

    /// <summary>Gives a sheet the looks it had in a view; whether it was hidden in it, null for a sheet the view does not know.</summary>
    public static SheetVisibility? Show(Worksheet sheet, string id, bool print, bool lines)
    {
        XElement? view = null;
        if (sheet.HasCells)
            view = Find(sheet, id);
        else if (sheet.Kind == SheetKind.Chart && sheet.Part != null && sheet.Workbook.Package.Exists(sheet.Part))
            view = sheet.Workbook.Package.ReadXml(sheet.Part).Root!.Elements().FirstOrDefault(e => e.Name.LocalName == Section)?.Elements().FirstOrDefault(e => (string?)e.Attribute("guid") == id);
        if (view == null)
            return null;
        if (sheet.HasCells)
        {
            ShowLooks(sheet, view);
            if (print)
                ShowPrinting(sheet, id, view);
            // Excel ends at the first protected sheet it comes to and leaves those behind it as they are; here only the protected one keeps its rows.
            if (lines && Refusals.Protection(sheet) == null)
                ShowLines(sheet, id, view);
        }
        return (string?)view.Attribute("state") switch { "hidden" => SheetVisibility.Hidden, "veryHidden" => SheetVisibility.VeryHidden, _ => SheetVisibility.Visible };
    }

    static void ShowLooks(Worksheet sheet, XElement kept)
    {
        var symbols = SheetSections.Flag(kept, "outlineSymbols", true);
        if (sheet.View.OutlineSymbols != symbols)
            sheet.View = sheet.View with { OutlineSymbols = symbols };
        sheet.ChangeView(view =>
        {
            foreach (var (name, own, usual) in Looks)
                view.SetAttributeValue(name, Plain((string?)kept.Attribute(own)) is { } value && value != usual ? value : null);
            view.SetAttributeValue("defaultGridColor", view.Attribute("colorId") == null ? null : "0");
            var main = view.Name.Namespace;
            view.Elements().Where(e => e.Name.LocalName is "pane" or "selection").Remove();
            var pane = kept.Elements().FirstOrDefault(e => e.Name.LocalName == "pane");
            var selection = kept.Elements().FirstOrDefault(e => e.Name.LocalName == "selection");
            var made = new List<XElement>();
            if (pane != null)
            {
                made.Add(Bare(pane, main));
                // The panes beside the one that was active have the cell at their corner selected.
                var active = (string?)pane.Attribute("activePane") ?? "topLeft";
                if (CellRef.TryParse((string?)pane.Attribute("topLeftCell"), out var corner) && pane.Attribute("xSplit") != null && pane.Attribute("ySplit") != null)
                {
                    foreach (var (name, cell) in new[] { ("topRight", new CellRef(0, corner.Column)), ("bottomLeft", new CellRef(corner.Row, 0)) })
                    {
                        if (name != active)
                            made.Add(new XElement(main + "selection", new XAttribute("pane", name), new XAttribute("activeCell", cell.ToString()), new XAttribute("sqref", cell.ToString())));
                    }
                }
            }
            if (selection != null)
                made.Add(Bare(selection, main));
            view.AddFirst(made);
        });
    }

    static void ShowPrinting(Worksheet sheet, string id, XElement kept)
    {
        var fit = SheetSections.Flag(kept, "fitToPage", false);
        if (sheet.PageSetup.Fit != null != fit)
            sheet.PageSetup = sheet.PageSetup with { Fit = fit ? new PageFit(1, 1) : null };
        var main = XNamespace.Get(sheet.MainNamespace);
        foreach (var name in Printing)
        {
            var wanted = kept.Elements().FirstOrDefault(e => e.Name.LocalName == name);
            if (wanted == null && SheetSections.Find(sheet, name) == null)
                continue;
            SheetSections.Change(sheet, name, element =>
            {
                // The printer's own settings stay those of the sheet.
                var printer = element.Attributes().Where(a => a.Name.Namespace != XNamespace.None && !a.IsNamespaceDeclaration).ToList();
                element.RemoveAll();
                if (wanted == null)
                    return;
                var copy = Bare(wanted, main);
                element.Add(copy.Attributes().Where(a => !a.IsNamespaceDeclaration), printer, copy.Nodes());
            });
        }
        foreach (var (what, name) in new[] { ("PrintArea", AreaName), ("PrintTitles", TitlesName) })
        {
            if (Named(sheet, id, what) is { } text)
                sheet.Workbook.Names.Put(name, text, sheet);
            else
                sheet.Workbook.Names.Remove(name, sheet);
        }
    }

    static void ShowLines(Worksheet sheet, string id, XElement kept)
    {
        Filtering.Remove(sheet);
        if (kept.Elements().FirstOrDefault(e => e.Name.LocalName == "autoFilter") is { } filter && SheetSections.Flag(kept, "showAutoFilter", true)
            && (Ranges(Named(sheet, id, "FilterData")).FirstOrDefault() is { Count: > 1 } named ? named : RangeRef.TryParse((string?)filter.Attribute("ref"), out var own) ? own : default) is { Count: > 1 } range)
        {
            Filtering.Put(sheet, range, Bare(filter, XNamespace.Get(sheet.MainNamespace)).Elements());
            Filtering.Reapply(sheet);
        }
        // Columns keep their width where they are hidden in both; the rows a filter hides are its own.
        var columns = new HashSet<int>(Ranges(Named(sheet, id, "Cols")).SelectMany(r => Enumerable.Range(r.Column, r.Columns)));
        foreach (var (first, last) in Runs(0, Grid.Columns - 1, c => !columns.Contains(c) && sheet.IsColumnHidden(c)))
            sheet.ShowColumns(first, last);
        foreach (var (first, last) in Runs(0, Grid.Columns - 1, c => columns.Contains(c) && !sheet.IsColumnHidden(c)))
            sheet.HideColumns(first, last);
        var rows = Ranges(Named(sheet, id, "Rows"));
        if (sheet.Cells.HidesNew && !rows.Exists(r => r.LastRow == Grid.Rows - 1))
            sheet.ShowRows(0, Grid.Rows - 1);
        // Where the view filters the sheet, rows beside the filter that were hidden since stay so (measured).
        if (!SheetSections.Flag(kept, "filter", false))
        {
            foreach (var (first, last) in Runs(0, sheet.Cells.RowCount - 1, r => sheet.IsRowHidden(r) && !rows.Exists(w => r >= w.Row && r <= w.LastRow)).ToList())
                sheet.ShowRows(first, last);
        }
        foreach (var range2 in rows.OrderBy(r => r.LastRow == Grid.Rows - 1 ? 0 : 1))
            sheet.HideRows(range2.Row, range2.LastRow);
        Filtering.Done(sheet);
    }

    /// <summary>The ranges a name holds: one or several of its sheet, with commas between them; none where it has lost its cells.</summary>
    static List<RangeRef> Ranges(string? text)
    {
        var ranges = new List<RangeRef>();
        var (start, quoted) = (0, false);
        for (var i = 0; i <= (text?.Length ?? -1); i++)
        {
            if (i < text!.Length && text[i] == '\'')
                quoted = !quoted;
            if (i < text.Length && (quoted || text[i] != ','))
                continue;
            var part = text[start..i];
            start = i + 1;
            if (RangeRef.TryParse(part[(part.LastIndexOf('!') + 1)..].Replace("$", "", StringComparison.Ordinal), out var range))
                ranges.Add(range);
        }
        return ranges;
    }

    static IEnumerable<(int First, int Last)> Runs(int first, int last, Func<int, bool> of)
    {
        for (var i = first; i <= last; i++)
        {
            if (!of(i))
                continue;
            var start = i;
            while (i < last && of(i + 1))
                i++;
            yield return (start, i);
        }
    }
}
