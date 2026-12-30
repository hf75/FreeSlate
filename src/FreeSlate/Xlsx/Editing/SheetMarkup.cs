using System.Globalization;
using System.Xml.Linq;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Sorting;

namespace FreeSlate.Xlsx.Editing;

/// <summary>
/// What the markup of a sheet beside its cells says about cells, after an edit that moves them (measured against
/// Excel 16): merged cells, hyperlinks and the ranges of ignored errors and protected ranges move, grow and shrink as
/// references do and go where their cells go; the filter moves with its range and goes with its header row; page
/// breaks move with the line after them; columns put in take the width and format of the column before them;
/// conditional formats and validations move their ranges and adjust their formulas, which are written for the first
/// cell of their ranges, and split where the formulas no longer read alike from all their cells. Formulas of
/// conditional formats, validations and sparklines on other sheets follow the cells they name.
/// </summary>
static partial class SheetMarkup
{
    /// <summary>What of a sheet's markup an edit rewrites.</summary>
    [Flags]
    public enum Kinds
    {
        /// <summary>Formats by condition.</summary>
        Conditions = 1,

        /// <summary>Formats by condition of the sheet's own cells, without those of parts of pivot tables.</summary>
        OwnConditions = 8,

        /// <summary>Validations.</summary>
        Validations = 2,

        /// <summary>Everything else: merged cells, hyperlinks, the filter, sparklines and the rest.</summary>
        Others = 4,

        All = Conditions | Validations | Others,
    }

    /// <summary>Rewrites the sections of a sheet for an edit (those of the kinds given); false where nothing changed.</summary>
    public static bool Rewrite(Worksheet sheet, CellEdit edit, ReferenceRewriter rewriter, Kinds kinds = Kinds.All)
    {
        var edited = edit.Touches(sheet) && (kinds & Kinds.Others) != 0;
        var line = edit as LineEdit;
        var changed = false;
        for (var i = 0; i < sheet.Sections.Count; i++)
        {
            var section = sheet.Sections[i];
            if (section.Markup == null)
                continue;
            Func<XElement, List<XElement>?>? handler = section.Name switch
            {
                "mergeCells" when edited => e => Merges(e, sheet, edit),
                "hyperlinks" when edited => e => Links(e, sheet, edit),
                "autoFilter" when edited => e => Filter(e, sheet, edit),
                "sortState" when edited => e => Sort(e, sheet, edit) ? [e] : null,
                "cols" when edited && line is { Rows: false, Whole: true } => e => Columns(e, line, sheet.DefaultWidth),
                "rowBreaks" when edited && line is { Rows: true, Whole: true } => e => Breaks(e, line),
                "colBreaks" when edited && line is { Rows: false, Whole: true } => e => Breaks(e, line),
                "ignoredErrors" when edited => e => Checking.IgnoredErrors.After(e, sheet, edit),
                "protectedRanges" when edited => e => Sqrefs(e, "protectedRange", sheet, edit),
                "scenarios" when edited => e => Scenarios.Moved(e, sheet, edit),
                "dataValidations" when (kinds & Kinds.Validations) != 0 => e => Validations(e, sheet, edit, rewriter),
                "conditionalFormatting" when (kinds & Kinds.Conditions) != 0 || (kinds & Kinds.OwnConditions) != 0 => e => Rewritten(e, kinds) ? Conditions(e, sheet, edit, rewriter) : null,
                "extLst" => e => Extensions(e, sheet, edit, rewriter, kinds) ? [e] : null,
                _ => null,
            };
            if (handler == null || Parse(section.Markup) is not { } element || handler(element) is not { } replacement)
                continue;
            changed = true;
            sheet.Sections.RemoveAt(i);
            foreach (var made in replacement)
                sheet.Sections.Insert(i++, new SheetSection(section.Name, made.ToString(SaveOptions.DisableFormatting)));
            i--;
        }
        return changed;
    }

    /// <summary>Whether a format by condition is one of the kinds an edit rewrites.</summary>
    static bool Rewritten(XElement format, Kinds kinds) => (kinds & Kinds.Conditions) != 0 || (kinds & Kinds.OwnConditions) != 0 && (string?)format.Attribute("pivot") is not ("1" or "true");

    internal static XElement? Parse(string markup)
    {
        try
        {
            return XElement.Parse(markup, LoadOptions.PreserveWhitespace);
        }
        catch (System.Xml.XmlException)
        {
            return null;
        }
    }

    static IEnumerable<XElement> Children(XElement element, string local) => element.Elements().Where(e => e.Name.LocalName == local);

    /// <summary>Where a range of the sheet is after the edit: the range given back, or null where it is gone.</summary>
    static RangeRef? Map(Worksheet sheet, CellEdit edit, RangeRef range, out bool changed)
    {
        var (named, area) = (sheet, range);
        var fate = edit.Map(ref named, ref area, range.IsSingleCell);
        changed = fate != Fate.Kept;
        return fate == Fate.Lost || !ReferenceEquals(named, sheet) ? null : area;
    }

    /// <summary>Merged cells move, grow and shrink as their range does; one of a single cell is none, and one cells are shifted through is unmerged.</summary>
    static List<XElement>? Merges(XElement element, Worksheet sheet, CellEdit edit)
    {
        var changed = false;
        foreach (var merge in Children(element, "mergeCell").ToList())
        {
            if ((string?)merge.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var range))
                continue;
            // Cells shifted through a merged range part it: Excel unmerges it (measured: A35:B36 goes when A36 is put in to the right).
            var cut = edit is LineEdit { Whole: false } line && ReferenceEquals(sheet, edit.Sheet) && Refusals.Across(line, range);
            var any = false;
            var moved = cut ? null : Map(sheet, edit, range, out any);
            if (!cut && !any)
                continue;
            changed = true;
            // A range that comes to one cell is merged no longer; one that was a single cell stays (measured: a merge of A6 alone is one of A7 once a row is put in above).
            if (moved is not { } area || area.IsSingleCell && !range.IsSingleCell)
                merge.Remove();
            else
                merge.SetAttributeValue("ref", area.ToMarkup());
        }
        return changed ? Counted(element, "mergeCell") : null;
    }

    /// <summary>The element with its count of children of a kind written anew; none where it has no such children left.</summary>
    static List<XElement> Counted(XElement element, string child)
    {
        var count = Children(element, child).Count();
        if (count == 0)
            return [];
        if (element.Attribute("count") != null)
            element.SetAttributeValue("count", count);
        return [element];
    }

    /// <summary>A hyperlink goes where its cell goes and goes with it; the place it leads to stays as it is written.</summary>
    static List<XElement>? Links(XElement element, Worksheet sheet, CellEdit edit)
    {
        var changed = false;
        foreach (var link in Children(element, "hyperlink").ToList())
        {
            if ((string?)link.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var range))
                continue;
            var moved = Map(sheet, edit, range, out var any);
            if (!any)
                continue;
            changed = true;
            if (moved is { } area)
                link.SetAttributeValue("ref", area.ToMarkup());
            else
                link.Remove();
        }
        return changed ? Counted(element, "hyperlink") : null;
    }

    /// <summary>
    /// The filter moves with its range; its columns are counted from its first one. Taking out its header row takes the
    /// filter away, and with it the name Excel keeps for its range (measured).
    /// </summary>
    static List<XElement>? Filter(XElement element, Worksheet sheet, CellEdit edit)
    {
        if ((string?)element.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var range))
            return null;
        if (edit is LineEdit { Rows: true, Insert: false } line && range.Row >= line.At && range.Row <= line.Last
            && line.BandFirst <= range.Column && line.BandLast >= range.LastColumn)
        {
            sheet.Workbook.Names.Remove("_xlnm._FilterDatabase", sheet);
            return [];
        }
        var moved = Map(sheet, edit, range, out var changed);
        if (moved is not { } area)
        {
            if (!changed)
                return null;
            sheet.Workbook.Names.Remove("_xlnm._FilterDatabase", sheet);
            return [];
        }
        if (changed)
            element.SetAttributeValue("ref", area.ToMarkup());
        // The columns of the filter by their place in it.
        if (edit is LineEdit { Rows: false } columns && changed)
        {
            foreach (var filter in Children(element, "filterColumn").ToList())
            {
                if (!int.TryParse((string?)filter.Attribute("colId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id))
                    continue;
                var at = columns.Line(range.Column + id);
                if (at < 0)
                {
                    filter.Remove();
                    continue;
                }
                if (at - area.Column != id)
                    filter.SetAttributeValue("colId", at - area.Column);
            }
        }
        foreach (var sort in Children(element, "sortState").ToList())
            changed |= Sort(sort, sheet, edit);
        return changed ? [element] : null;
    }

    /// <summary>A sort's range and those of its conditions move; a condition whose cells are gone goes.</summary>
    static bool Sort(XElement element, Worksheet sheet, CellEdit edit)
    {
        var changed = false;
        foreach (var target in new[] { element }.Concat(SortMarkup.Conditions(element)).ToList())
        {
            if ((string?)target.Attribute("ref") is not { } text || !RangeRef.TryParse(text, out var range))
                continue;
            var moved = Map(sheet, edit, range, out var any);
            if (!any)
                continue;
            changed = true;
            if (moved is { } area)
                target.SetAttributeValue("ref", area.ToMarkup());
            else if (target != element)
                SortMarkup.Remove(target);
        }
        return changed;
    }

    /// <summary>What a column says of itself alone, which the columns put in beside it do not take from it.</summary>
    static readonly string[] Alone = ["bestFit", "hidden", "collapsed"];

    /// <summary>
    /// Columns put in beside a column with what that one has, but what it says of itself alone: beside a hidden one without any width they are as
    /// wide as the others of the sheet (measured with Excel).
    /// </summary>
    static XElement PutIn(XElement col, double usual)
    {
        var made = new XElement(col);
        foreach (var name in Alone)
            made.SetAttributeValue(name, null);
        if (double.TryParse((string?)made.Attribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, out var width) && width <= 0)
        {
            made.SetAttributeValue("width", usual.ToString("R", CultureInfo.InvariantCulture));
            made.SetAttributeValue("customWidth", null);
        }
        return made;
    }

    /// <summary>
    /// Columns put in take what the column before them is given but the width fitted to their contents (measured: put
    /// in at C, beside a B 15 wide, the new column is 15 wide; beside an A fitted to its contents, B is as wide without
    /// bestFit); columns taken out take their widths with them, and the others move, but a run that reaches the last
    /// column of the sheet still reaches it (measured: EP:XFD is EO:XFD once A is gone).
    /// </summary>
    static List<XElement>? Columns(XElement element, LineEdit edit, double usual)
    {
        var changed = false;
        foreach (var col in Children(element, "col").ToList())
        {
            if (!int.TryParse((string?)col.Attribute("min"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var min)
                || !int.TryParse((string?)col.Attribute("max"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var max))
                continue;
            var (first, last) = (min - 1, Math.Min(max, Grid.Columns) - 1);
            int newFirst, newLast;
            if (edit is { Insert: true, Plain: true })
            {
                changed |= ColumnsApart(col, edit, first, last, usual);
                continue;
            }
            if (edit.Insert)
            {
                newFirst = first >= edit.At ? first + edit.Count : first;
                // A run that reaches the column before the new ones gives them what it has.
                newLast = last >= edit.At - 1 ? last + edit.Count : last;
                if (first < edit.At && newLast >= edit.At && (Alone.Any(name => (string?)col.Attribute(name) is "1" or "true") || SheetSections.Number(col, "width") <= 0))
                {
                    // Split where the new columns are: they are not fitted to contents they do not have, nor hidden, nor do they stand for a folded group.
                    var made = PutIn(col, usual);
                    made.SetAttributeValue("min", edit.At + 1);
                    made.SetAttributeValue("max", Math.Min(edit.At + edit.Count, Grid.Columns));
                    col.AddAfterSelf(made);
                    if (last >= edit.At && edit.At + edit.Count < Grid.Columns)
                    {
                        var rest = new XElement(col);
                        rest.SetAttributeValue("min", edit.At + edit.Count + 1);
                        rest.SetAttributeValue("max", Math.Min(last + edit.Count, Grid.Columns - 1) + 1);
                        made.AddAfterSelf(rest);
                    }
                    col.SetAttributeValue("max", edit.At);
                    changed = true;
                    continue;
                }
            }
            else
            {
                var (from, to) = (first, last);
                if (from >= edit.At && from <= edit.Last)
                    from = edit.Last + 1;
                if (to >= edit.At && to <= edit.Last)
                    to = edit.At - 1;
                if (from > to)
                {
                    col.Remove();
                    changed = true;
                    continue;
                }
                newFirst = edit.Line(from);
                newLast = to == Grid.Columns - 1 ? to : edit.Line(to);
            }
            if (newFirst >= Grid.Columns)
            {
                col.Remove();
                changed = true;
                continue;
            }
            newLast = Math.Min(newLast, Grid.Columns - 1);
            if (newFirst == first && newLast == last)
                continue;
            changed = true;
            col.SetAttributeValue("min", newFirst + 1);
            col.SetAttributeValue("max", newLast + 1);
        }
        return changed ? Counted(element, "col") : null;
    }

    /// <summary>Columns put in take nothing from the one before them: a run of columns goes on behind them; where they take after the one behind, they have what that has.</summary>
    /// <returns>Whether the run is another now.</returns>
    static bool ColumnsApart(XElement col, LineEdit edit, int first, int last, double usual)
    {
        if (last < edit.At)
            return false;
        var runs = new List<(int First, int Last, bool Made)>();
        if (first < edit.At)
            runs.Add((first, edit.At - 1, false));
        if (edit.Behind && first <= edit.At)
            runs.Add((edit.At, edit.Last, true));
        runs.Add((Math.Max(first, edit.At) + edit.Count, last == Grid.Columns - 1 ? last : last + edit.Count, false));
        var after = col;
        foreach (var run in runs.Where(r => r.First < Grid.Columns))
        {
            var made = run.Made ? PutIn(col, usual) : new XElement(col);
            made.SetAttributeValue("min", run.First + 1);
            made.SetAttributeValue("max", Math.Min(run.Last, Grid.Columns - 1) + 1);
            after.AddAfterSelf(made);
            after = made;
        }
        col.Remove();
        return true;
    }

    /// <summary>A page break stands before a line and moves with it; it goes with the line.</summary>
    static List<XElement>? Breaks(XElement element, LineEdit edit)
    {
        var changed = false;
        foreach (var brk in Children(element, "brk").ToList())
        {
            if (!int.TryParse((string?)brk.Attribute("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out var id))
                continue;
            var at = edit.Line(id);
            if (at == id)
                continue;
            changed = true;
            if (at < 0 || at > edit.Max)
                brk.Remove();
            else
                brk.SetAttributeValue("id", at);
        }
        if (!changed)
            return null;
        var breaks = Children(element, "brk").ToList();
        if (breaks.Count == 0)
            return [];
        element.SetAttributeValue("count", breaks.Count);
        if (element.Attribute("manualBreakCount") != null)
            element.SetAttributeValue("manualBreakCount", breaks.Count(b => (string?)b.Attribute("man") is "1" or "true"));
        return [element];
    }

    /// <summary>Lists of ranges (sqref) of a kind of child: each range moves as a reference does; one whose ranges are all gone goes.</summary>
    static List<XElement>? Sqrefs(XElement element, string child, Worksheet sheet, CellEdit edit)
    {
        var changed = false;
        foreach (var item in Children(element, child).ToList())
        {
            if ((string?)item.Attribute("sqref") is not { } text || !RangeRef.TryParseList(text, out var ranges))
                continue;
            if (MapList(sheet, edit, ranges) is not { } moved)
                continue;
            changed = true;
            if (moved.Count == 0)
                item.Remove();
            else
                item.SetAttributeValue("sqref", Sqref(moved));
        }
        return changed ? Counted(element, child) : null;
    }

    /// <summary>A list of ranges after the edit, null where it stays as it is.</summary>
    static List<RangeRef>? MapList(Worksheet sheet, CellEdit edit, List<RangeRef> ranges)
    {
        List<RangeRef>? moved = null;
        for (var i = 0; i < ranges.Count; i++)
        {
            var area = Map(sheet, edit, ranges[i], out var changed);
            if (!changed && moved == null)
                continue;
            moved ??= ranges.Take(i).ToList();
            if (area is { } kept)
                moved.Add(kept);
        }
        return moved;
    }

    internal static string Sqref(IEnumerable<RangeRef> ranges) => string.Join(" ", ranges.Select(r => r.ToMarkup()));

    /// <summary>Validations: each moves its ranges and adjusts its formulas, and splits where they no longer read alike.</summary>
    static List<XElement>? Validations(XElement element, Worksheet sheet, CellEdit edit, ReferenceRewriter rewriter)
    {
        var changed = false;
        foreach (var validation in Children(element, "dataValidation").ToList())
        {
            if ((string?)validation.Attribute("sqref") is not { } text || !RangeRef.TryParseList(text, out var ranges) || ranges.Count == 0)
                continue;
            var formulas = new[] { Children(validation, "formula1").FirstOrDefault(), Children(validation, "formula2").FirstOrDefault() };
            if (Blocks.Rewrite(sheet, ranges, formulas.Select(f => f?.Value).ToArray(), edit, rewriter) is not { } blocks)
                continue;
            changed = true;
            foreach (var (blockRanges, texts) in blocks)
            {
                var made = new XElement(validation);
                made.SetAttributeValue("sqref", Sqref(blockRanges));
                var parts = new[] { Children(made, "formula1").FirstOrDefault(), Children(made, "formula2").FirstOrDefault() };
                for (var f = 0; f < parts.Length; f++)
                {
                    if (parts[f] != null && texts[f] != null)
                        parts[f]!.Value = texts[f]!;
                }
                validation.AddBeforeSelf(made);
            }
            validation.Remove();
        }
        return changed ? Counted(element, "dataValidation") : null;
    }

    /// <summary>A conditional format: its ranges move and its rules' formulas are adjusted; split where they no longer read alike.</summary>
    static List<XElement>? Conditions(XElement element, Worksheet sheet, CellEdit edit, ReferenceRewriter rewriter)
    {
        if ((string?)element.Attribute("sqref") is not { } text || !RangeRef.TryParseList(text, out var ranges) || ranges.Count == 0)
            return null;
        var holders = Formulas(element);
        if (Blocks.Rewrite(sheet, ranges, holders.Select(h => h.Text).ToArray(), edit, rewriter, conditions: true) is not { } blocks)
            return null;
        var result = new List<XElement>();
        foreach (var (blockRanges, texts) in blocks)
        {
            var made = new XElement(element);
            made.SetAttributeValue("sqref", Sqref(blockRanges));
            var madeHolders = Formulas(made);
            for (var f = 0; f < madeHolders.Count; f++)
            {
                if (texts[f] != null)
                    madeHolders[f].Set(texts[f]!);
            }
            result.Add(made);
        }
        return result;
    }

    /// <summary>A formula of a conditional format: an element's text, or a threshold's value (a cfvo's val).</summary>
    internal sealed record Holder(XElement Element, XAttribute? Attribute)
    {
        public string Text => Attribute?.Value ?? Element.Value;

        public void Set(string text)
        {
            if (Attribute != null)
                Attribute.Value = text;
            else
                Element.Value = text;
        }
    }

    internal static List<Holder> Formulas(XElement format)
    {
        var holders = new List<Holder>();
        foreach (var rule in Children(format, "cfRule"))
        {
            foreach (var part in rule.Descendants())
            {
                if (part.Name.LocalName == "formula")
                    holders.Add(new Holder(part, null));
                else if (part.Name.LocalName == "cfvo" && part.Attribute("val") is { } value)
                    holders.Add(new Holder(part, value));
            }
        }
        return holders;
    }

    /// <summary>
    /// Lines put in take the sparklines of the line before them, in the same group, reading their data from the new
    /// line as a formula copied there would (measured: a row put in at 10 gets B10 with C10:P10 beside B9 with C9:P9).
    /// </summary>
    static bool Extend(XElement group, LineEdit line)
    {
        var changed = false;
        foreach (var sparkline in group.Descendants().Where(e => e.Name.LocalName == "sparkline").ToList())
        {
            var place = Children(sparkline, "sqref").FirstOrDefault();
            if (place == null || !RangeRef.TryParse(place.Value, out var cell) || !cell.IsSingleCell)
                continue;
            var (along, across) = line.Rows ? (cell.Row, cell.Column) : (cell.Column, cell.Row);
            if (along != line.At - 1 || across < line.BandFirst || across > line.BandLast)
                continue;
            var data = Children(sparkline, "f").FirstOrDefault()?.Value;
            var after = sparkline;
            for (var i = 1; i <= line.Count && along + i <= line.Max; i++)
            {
                var (row, column) = line.Rows ? (cell.Row + i, cell.Column) : (cell.Row, cell.Column + i);
                var made = new XElement(sparkline);
                Children(made, "sqref").First().Value = new CellRef(row, column).ToString();
                if (data != null && Children(made, "f").FirstOrDefault() is { } madeData)
                    madeData.Value = FormulaText.At(new Formula(data, cell.Row, cell.Column), row, column);
                after.AddAfterSelf(made);
                after = made;
                changed = true;
            }
        }
        return changed;
    }

    /// <summary>The extensions: conditional formats and validations of the newer kind, and sparklines.</summary>
    static bool Extensions(XElement list, Worksheet sheet, CellEdit edit, ReferenceRewriter rewriter, Kinds kinds)
    {
        var changed = false;
        foreach (var format in list.Descendants().Where(e => e.Name.LocalName == "conditionalFormatting" && Rewritten(e, kinds) && e.Name.NamespaceName.Contains("2009", StringComparison.Ordinal)).ToList())
        {
            var sqref = Children(format, "sqref").FirstOrDefault();
            if (sqref == null || !RangeRef.TryParseList(sqref.Value, out var ranges) || ranges.Count == 0)
                continue;
            var formulas = Children(format, "cfRule").SelectMany(r => r.Descendants().Where(e => e.Name.LocalName == "f")).ToList();
            if (Blocks.Rewrite(sheet, ranges, formulas.Select(f => (string?)f.Value).ToArray(), edit, rewriter, conditions: true) is not { } blocks)
                continue;
            changed = true;
            foreach (var (blockRanges, texts) in blocks)
            {
                var made = new XElement(format);
                Children(made, "sqref").First().Value = Sqref(blockRanges);
                var madeFormulas = Children(made, "cfRule").SelectMany(r => r.Descendants().Where(e => e.Name.LocalName == "f")).ToList();
                for (var f = 0; f < madeFormulas.Count; f++)
                {
                    if (texts[f] != null)
                        madeFormulas[f].Value = texts[f]!;
                }
                format.AddBeforeSelf(made);
            }
            format.Remove();
        }
        foreach (var validation in list.Descendants().Where(e => (kinds & Kinds.Validations) != 0 && e.Name.LocalName == "dataValidation" && e.Name.NamespaceName.Contains("2009", StringComparison.Ordinal)).ToList())
        {
            var sqref = Children(validation, "sqref").FirstOrDefault();
            if (sqref == null || !RangeRef.TryParseList(sqref.Value, out var ranges) || ranges.Count == 0)
                continue;
            var formulas = Children(validation, "formula1").Concat(Children(validation, "formula2")).SelectMany(f => Children(f, "f")).ToList();
            if (Blocks.Rewrite(sheet, ranges, formulas.Select(f => (string?)f.Value).ToArray(), edit, rewriter) is not { } blocks)
                continue;
            changed = true;
            var parent = validation.Parent;
            foreach (var (blockRanges, texts) in blocks)
            {
                var made = new XElement(validation);
                Children(made, "sqref").First().Value = Sqref(blockRanges);
                var madeFormulas = Children(made, "formula1").Concat(Children(made, "formula2")).SelectMany(f => Children(f, "f")).ToList();
                for (var f = 0; f < madeFormulas.Count; f++)
                {
                    if (texts[f] != null)
                        madeFormulas[f].Value = texts[f]!;
                }
                validation.AddBeforeSelf(made);
            }
            validation.Remove();
            if (parent?.Attribute("count") != null)
                parent.SetAttributeValue("count", Children(parent, "dataValidation").Count());
        }
        foreach (var group in list.Descendants().Where(e => (kinds & Kinds.Others) != 0 && e.Name.LocalName == "sparklineGroup").ToList())
        {
            // The data of each sparkline, and the dates of the group, name the same cells wherever they are.
            foreach (var formula in group.Descendants().Where(e => e.Name.LocalName == "f").ToList())
            {
                if (FormulaParser.TryParse(formula.Value, 0, 0) is { } parsed && rewriter.Fixed(parsed, sheet) is { } rewritten)
                {
                    formula.Value = FormulaWriter.Write(rewritten, 0, 0);
                    changed = true;
                }
            }
            if (!edit.Touches(sheet))
                continue;
            foreach (var sparkline in group.Descendants().Where(e => e.Name.LocalName == "sparkline").ToList())
            {
                var place = Children(sparkline, "sqref").FirstOrDefault();
                if (place == null || !RangeRef.TryParse(place.Value, out var cell))
                    continue;
                var moved = Map(sheet, edit, cell, out var any);
                if (!any)
                    continue;
                changed = true;
                if (moved is { } area)
                    place.Value = area.ToMarkup();
                else
                    sparkline.Remove();
            }
            if (edit is LineEdit { Insert: true, Plain: false, At: > 0 } line)
                changed |= Extend(group, line);
            if (!group.Descendants().Any(e => e.Name.LocalName == "sparkline"))
                group.Remove();
        }
        return changed;
    }
}

/// <summary>
/// Ranges with formulas written for their first cell (the first row and the first column of all of them): conditional
/// formats and validations. After an edit each of their cells reads its formula as before from where it is now; cells
/// whose formulas read alike stay together. Where all do, the ranges move, grow and shrink as references do, cells put
/// in among them included; where some read otherwise, the ranges split into one list for each way the formulas read
/// (measured: B2:B20 with B2&gt;A2 after B13:C13 is taken out upwards is B2:B12 with B2&gt;A2 and B13:B19 with B13&gt;A14).
/// </summary>
static class Blocks
{
    /// <summary>The lists of ranges with their formulas after the edit; null where nothing changes, none where all cells are gone.</summary>
    public static List<(List<RangeRef> Ranges, string?[] Formulas)>? Rewrite(Worksheet sheet, List<RangeRef> ranges, string?[] formulas, CellEdit edit, ReferenceRewriter rewriter, bool conditions = false)
    {
        var top = ranges.Min(r => r.Row);
        var left = ranges.Min(r => r.Column);
        var parsed = new ParsedFormula?[formulas.Length];
        for (var i = 0; i < formulas.Length; i++)
        {
            if (formulas[i] is { Length: > 0 } text)
                parsed[i] = FormulaParser.TryParse(text, top, left);
        }
        if (edit is RowStretch stretch)
        {
            // Every cell stays, the ranges follow the rows of a table as references do, their formulas written for their first cell.
            var followed = ranges.Select(range =>
            {
                var (named, area) = (sheet, range);
                if (stretch.Marks && edit.Map(ref named, ref area, range.IsSingleCell && !stretch.Singles) == Fate.Moved && conditions && stretch.Conditioned is { } end)
                    area = area with { LastRow = end };
                return area;
            }).ToList();
            var written = new string?[formulas.Length];
            for (var i = 0; i < formulas.Length; i++)
            {
                var tree = parsed[i] is { } own ? rewriter.Cell(own, sheet, top, left, sheet, top, left) ?? own : null;
                written[i] = tree == null ? formulas[i] : FormulaWriter.Write(tree, followed.Min(r => r.Row), followed.Min(r => r.Column));
            }
            return followed.SequenceEqual(ranges) && written.SequenceEqual(formulas) ? null : [(followed, written)];
        }
        // The edit's lines on this sheet: its cells move with them; the cells of other sheets stay where they are.
        var line = ReferenceEquals(sheet, edit.Sheet) ? edit as LineEdit : null;
        // The rectangles of other edits this sheet's ranges are cut at.
        var cuts = edit.Cuts(sheet).ToList();
        if (line == null && edit is LineEdit)
        {
            // Cells that stay where they are: their formulas, read at the first cell, follow the cells they name.
            var kept = new string?[formulas.Length];
            for (var i = 0; i < formulas.Length; i++)
                kept[i] = parsed[i] is { } tree && rewriter.Cell(tree, sheet, top, left, sheet, top, left) is { } rewritten ? FormulaWriter.Write(rewritten, top, left) : formulas[i];
            return kept.SequenceEqual(formulas) ? null : [(ranges, kept)];
        }
        // Where the references of a conditional format reach what is moved or written over from some of its cells and
        // not from others, its ranges are cut there too, so that each piece reads its formulas in one way (measured:
        // A2:A1000 with AND(A2<>"",$B2=FALSE), once B2:C4 is moved to A662, is A2:A4 with $A662 and A5:A661 A665:A1000
        // with $B5; once B330:C330 are put in downwards, A2:A329 with $B2 and A330:A1000 with $B331). References relative
        // in all their coordinates read as at the first cell (C2:C8 with C2>B2 stays so once B5 is put in downwards), unless
        // all ranges lie in the columns that are moved (C3:C7 with C7, once cells are put in at C7, is C3 C7 with C8 and
        // C4:C6 C8 with C9), and so do validations (C1:C5 with A1 is C1:C5 with M40 once A1:B3 is moved to M40).
        var reached = !conditions ? [] : line is { Whole: false } ? Shifted(line) : line == null ? cuts : [];
        var (rowLines, columnLines) = reached.Count > 0 ? Reaching(parsed, reached, line != null && ranges.All(r => Within(line, r))) : ([], []);
        var (pieces, extensions, same) = Collect(rowLines.Count + columnLines.Count > 0);
        if (same && rowLines.Count + columnLines.Count > 0)
            (pieces, extensions, same) = Collect(false);
        if (pieces.Count == 0)
            return [];
        if (same && line is { Whole: true })
        {
            // As references move: areas grow where lines are put in among them and shrink where lines are taken out.
            var moved = new List<RangeRef>();
            var any = false;
            foreach (var range in ranges)
            {
                var (named, area) = (sheet, range);
                var fate = edit.Map(ref named, ref area, range.IsSingleCell);
                any |= fate != Fate.Kept;
                if (fate == Fate.Lost || !ReferenceEquals(named, sheet))
                    continue;
                if (Extension(line, range) is { } extension)
                {
                    any = true;
                    if (line!.Rows ? (area.Column, area.LastColumn) == (extension.Column, extension.LastColumn) : (area.Row, area.LastRow) == (extension.Row, extension.LastRow))
                        area = area.Union(extension);
                    else
                        moved.Add(extension);
                }
                moved.Add(area);
            }
            if (moved.Count == 0)
                return [];
            var texts = Texts(pieces[0].Trees, formulas, moved);
            if (!any && texts.SequenceEqual(formulas))
                return null;
            return [(moved, texts)];
        }
        // Cell by cell: each piece goes where its cells go, those whose formulas read alike together.
        if (line is { Within: true })
        {
            // The lines put in among a table's belong to the piece they moved.
            foreach (var extension in extensions)
            {
                var at = pieces.FindIndex(p => p.Key == extension.Key && (line.Rows
                    ? p.Moved.Row == extension.Moved.LastRow + 1 && (p.Moved.Column, p.Moved.LastColumn) == (extension.Moved.Column, extension.Moved.LastColumn)
                    : p.Moved.Column == extension.Moved.LastColumn + 1 && (p.Moved.Row, p.Moved.LastRow) == (extension.Moved.Row, extension.Moved.LastRow)));
                if (at < 0)
                    pieces.Add(extension);
                else
                    pieces[at] = pieces[at] with { Moved = pieces[at].Moved.Union(extension.Moved) };
            }
        }
        else
            pieces.AddRange(extensions);
        var blocks = new List<(List<RangeRef>, string?[])>();
        foreach (var group in pieces.GroupBy(p => p.Key))
        {
            var merged = Merge(group.Select(p => p.Moved).ToList());
            blocks.Add((merged, Texts(group.First().Trees, formulas, merged)));
        }
        if (blocks.Count == 1 && blocks[0].Item2.SequenceEqual(formulas)
            && blocks[0].Item1.OrderBy(r => r.Row).ThenBy(r => r.Column).SequenceEqual(Merge(ranges.ToList()).OrderBy(r => r.Row).ThenBy(r => r.Column)))
            return null;
        return blocks;

        (List<(RangeRef Moved, string Key, ParsedFormula?[] Trees)> Pieces, List<(RangeRef Moved, string Key, ParsedFormula?[] Trees)> Extensions, bool Same) Collect(bool split)
        {
            var pieces = new List<(RangeRef Moved, string Key, ParsedFormula?[] Trees)>();
            var extensions = new List<(RangeRef Moved, string Key, ParsedFormula?[] Trees)>();
            var same = true;
            foreach (var range in ranges)
            {
                foreach (var whole in Pieces(range, line, cuts))
                {
                    foreach (var cut in split ? Split(whole, rowLines, columnLines) : [whole])
                    {
                        var piece = cut;
                        var (to, r, c) = (sheet, piece.Row, piece.Column);
                        if (!edit.Place(ref to, ref r, ref c) || !ReferenceEquals(to, sheet))
                        {
                            // Cells taken out of a band keep what a range reaching beyond the band gives them, where no cells of
                            // the range take their place (measured: the validation of B1:B10 stays whole when B5:B6 are taken out
                            // to the left; I4:DX23 has no BL12:BL13 of its own once BM12:BM13 have moved there).
                            if (line is not { Insert: false, Whole: false } || Within(line, range) || Stays(line, range, piece) is not { } kept)
                                continue;
                            piece = kept;
                            (r, c) = (piece.Row, piece.Column);
                        }
                        var lastRow = r + piece.Rows - 1;
                        var lastColumn = c + piece.Columns - 1;
                        if (lastRow >= Grid.Rows || lastColumn >= Grid.Columns)
                            continue;
                        var trees = new ParsedFormula?[parsed.Length];
                        var key = new System.Text.StringBuilder();
                        for (var i = 0; i < parsed.Length; i++)
                        {
                            if (parsed[i] is not { } tree)
                                continue;
                            trees[i] = rewriter.Cell(tree, sheet, piece.Row, piece.Column, sheet, r, c) ?? tree;
                            key.Append(FormulaWriter.Write(trees[i]!, 0, 0)).Append('\u0001');
                        }
                        var text = key.ToString();
                        if (pieces.Count > 0 && pieces[0].Key != text)
                            same = false;
                        pieces.Add((new RangeRef(r, c, lastRow, lastColumn), text, trees));
                        // Cells put in right after the piece take its format, and with it what the piece has.
                        if ((line is not { Within: true } || (line.Rows ? range.LastRow : range.LastColumn) >= line.At) && Extension(line, piece) is { } extension)
                            extensions.Add((extension, text, trees));
                    }
                }
            }
            return (pieces, extensions, same);
        }
    }

    /// <summary>
    /// The rows and columns at which cells of a range begin or end to reach one of the rectangles with a reference of
    /// the formulas (read at the range's first cell) that names its own sheet with a coordinate fixed and one not.
    /// </summary>
    /// <param name="relative">References with no fixed coordinate count too.</param>
    static (List<int> Rows, List<int> Columns) Reaching(ParsedFormula?[] parsed, List<RangeRef> cuts, bool relative)
    {
        var (rows, columns) = (new List<int>(), new List<int>());
        foreach (var tree in parsed)
        {
            if (tree == null)
                continue;
            foreach (var reference in References(tree.Root).Where(r => r.Sheet == null))
            {
                var fixedOne = reference.Kind switch
                {
                    RefKind.Rows => reference.RowAbsolute1 || reference.RowAbsolute2,
                    RefKind.Columns => reference.ColumnAbsolute1 || reference.ColumnAbsolute2,
                    RefKind.Cell => reference.RowAbsolute1 || reference.ColumnAbsolute1,
                    _ => reference.RowAbsolute1 || reference.ColumnAbsolute1 || reference.RowAbsolute2 || reference.ColumnAbsolute2,
                };
                if (!fixedOne && !relative)
                    continue;
                foreach (var cut in cuts)
                {
                    // A reference whose fixed coordinates lie beside the rectangle reaches it from no cell.
                    if (reference.Kind != RefKind.Columns && Beside(reference.Row1, reference.RowAbsolute1, reference.Kind == RefKind.Cell ? reference.Row1 : reference.Row2,
                            reference.Kind == RefKind.Cell ? reference.RowAbsolute1 : reference.RowAbsolute2, cut.Row, cut.LastRow)
                        || reference.Kind != RefKind.Rows && Beside(reference.Column1, reference.ColumnAbsolute1, reference.Kind == RefKind.Cell ? reference.Column1 : reference.Column2,
                            reference.Kind == RefKind.Cell ? reference.ColumnAbsolute1 : reference.ColumnAbsolute2, cut.Column, cut.LastColumn))
                        continue;
                    if (reference.Kind != RefKind.Columns)
                    {
                        Add(rows, reference.Row1, reference.RowAbsolute1, cut.Row, cut.LastRow, Grid.Rows);
                        if (reference.Kind != RefKind.Cell)
                            Add(rows, reference.Row2, reference.RowAbsolute2, cut.Row, cut.LastRow, Grid.Rows);
                    }
                    if (reference.Kind != RefKind.Rows)
                    {
                        Add(columns, reference.Column1, reference.ColumnAbsolute1, cut.Column, cut.LastColumn, Grid.Columns);
                        if (reference.Kind != RefKind.Cell)
                            Add(columns, reference.Column2, reference.ColumnAbsolute2, cut.Column, cut.LastColumn, Grid.Columns);
                    }
                }
            }
        }
        return (rows, columns);

        // Fixed coordinates, both of them, that span none of the lines from first to last.
        static bool Beside(int one, bool oneFixed, int other, bool otherFixed, int first, int last) =>
            oneFixed && otherFixed && (Math.Max(one, other) < first || Math.Min(one, other) > last);

        // A relative coordinate reaches from first - distance to last - distance (around the sheet's edge).
        static void Add(List<int> lines, int stored, bool absolute, int first, int last, int size)
        {
            if (absolute)
                return;
            lines.Add((first - stored) & (size - 1));
            lines.Add((last + 1 - stored) & (size - 1));
        }
    }

    /// <summary>The cells a shift of cells takes out or moves.</summary>
    static List<RangeRef> Shifted(LineEdit line)
    {
        var list = new List<RangeRef>();
        if (!line.Insert)
            list.Add(Band(line.At, line.Last));
        var from = line.Insert ? line.At : line.Last + 1;
        if (from <= line.Max)
            list.Add(Band(from, line.Max));
        return list;

        RangeRef Band(int first, int last) =>
            line.Rows ? new RangeRef(first, line.BandFirst, last, line.BandLast) : new RangeRef(line.BandFirst, first, line.BandLast, last);
    }

    /// <summary>A range cut at rows and columns.</summary>
    static IEnumerable<RangeRef> Split(RangeRef range, List<int> rows, List<int> columns)
    {
        foreach (var (top, bottom) in Spans(range.Row, range.LastRow, rows))
        {
            foreach (var (left, right) in Spans(range.Column, range.LastColumn, columns))
                yield return new RangeRef(top, left, bottom, right);
        }

        static List<(int, int)> Spans(int first, int last, List<int> cuts)
        {
            var spans = new List<(int, int)>();
            var begin = first;
            foreach (var cut in cuts.Where(c => c > first && c <= last).Distinct().Order())
            {
                spans.Add((begin, cut - 1));
                begin = cut;
            }
            spans.Add((begin, last));
            return spans;
        }
    }

    /// <summary>
    /// The part of a piece taken out whose place no cells of the range take: those that come there from beyond the
    /// lines taken out lie outside the range. Null where all of them come from the range.
    /// </summary>
    static RangeRef? Stays(LineEdit line, RangeRef range, RangeRef piece)
    {
        // The cells of the range from beyond the lines taken out fill the place up to where the range ends.
        var end = (line.Rows ? range.LastRow : range.LastColumn) - line.Count;
        var (start, stop) = line.Rows ? (piece.Row, piece.LastRow) : (piece.Column, piece.LastColumn);
        var from = Math.Max(start, end + 1);
        if (from > stop)
            return null;
        return line.Rows ? new RangeRef(from, piece.Column, stop, piece.LastColumn) : new RangeRef(piece.Row, from, piece.LastRow, stop);
    }

    /// <summary>Whether a range lies in the band of an edit across the lines that move.</summary>
    static bool Within(LineEdit line, RangeRef range) =>
        line.Rows ? range.Column >= line.BandFirst && range.LastColumn <= line.BandLast : range.Row >= line.BandFirst && range.LastRow <= line.BandLast;

    /// <summary>
    /// The cells put in right after a range (below it where rows are put in, right of it where columns are), in the
    /// band of the edit: they take the format of the line before them, conditional formats and validations with it
    /// (measured: B2:B20 is B2:C20 after a column is put in at C). Null where none are.
    /// </summary>
    static RangeRef? Extension(LineEdit? line, RangeRef range)
    {
        if (line is not { Insert: true, Plain: false } || line.At == 0)
            return null;
        var (along, first, last) = line.Rows ? (range.LastRow, range.Column, range.LastColumn) : (range.LastColumn, range.Row, range.LastRow);
        if (along != line.At - 1)
            return null;
        var (from, to) = (Math.Max(first, line.BandFirst), Math.Min(last, line.BandLast));
        if (from > to)
            return null;
        var end = Math.Min(line.At + line.Count - 1, line.Max);
        return line.Rows ? new RangeRef(line.At, from, end, to) : new RangeRef(from, line.At, to, end);
    }

    /// <summary>The formulas written for the first cell of ranges; one that cannot be read stays as it is.</summary>
    static string?[] Texts(ParsedFormula?[] trees, string?[] formulas, List<RangeRef> ranges)
    {
        var top = ranges.Min(r => r.Row);
        var left = ranges.Min(r => r.Column);
        var texts = new string?[formulas.Length];
        for (var i = 0; i < formulas.Length; i++)
            texts[i] = trees[i] is { } tree ? FormulaWriter.Write(tree, top, left) : formulas[i];
        return texts;
    }

    /// <summary>
    /// A range cut into pieces whose cells move alike, as Excel cuts it: one the band does not reach stays whole; one it
    /// reaches is cut into rows first, at the lines that move (rows put in or taken out) or at the band's edges (columns),
    /// then the rows of pieces that reach the band into columns, at the band's edges or at the lines that move
    /// (measured: I4:DX23 is I4:DX11, I12:BK23 and BN12:DX23 besides the band after BL12:BM12 is put in downwards).
    /// Each piece's formulas are read at its first cell, as Excel reads them (measured: C2:C8 with C2&gt;B2 stays as it
    /// is when B5 is put in downwards, though C5 named B5). A range is cut at the rectangles of cells moved elsewhere
    /// or written over in the same way, rows first (measured: B2:B20 is B2:B11, B12:B16 and B17:B20 once B12:D16 is
    /// moved).
    /// </summary>
    static IEnumerable<RangeRef> Pieces(RangeRef range, LineEdit? line, List<RangeRef> cuts)
    {
        if (cuts.Count > 0)
        {
            IEnumerable<RangeRef> pieces = [range];
            foreach (var cut in cuts)
                pieces = pieces.SelectMany(p => Cut(p, cut)).ToList();
            foreach (var piece in pieces)
                yield return piece;
            yield break;
        }
        var (first, last) = line == null ? (0, -1) : line.Rows ? (range.Column, range.LastColumn) : (range.Row, range.LastRow);
        if (line == null || last < line.BandFirst || first > line.BandLast)
        {
            yield return range;
            yield break;
        }
        int[] along = line.Insert ? [line.At] : [line.At, line.Last + 1];
        int[] band = [line.BandFirst, line.BandLast + 1];
        foreach (var (top, bottom) in Bounds(range.Row, range.LastRow, line.Rows ? along : band))
        {
            // The rows that reach what moves: from the place on (rows), or in the band (columns).
            var reached = line.Rows ? top >= line.At : top >= line.BandFirst && bottom <= line.BandLast;
            foreach (var (left, right) in reached ? Bounds(range.Column, range.LastColumn, line.Rows ? band : along) : [(range.Column, range.LastColumn)])
                yield return new RangeRef(top, left, bottom, right);
        }

        static List<(int, int)> Bounds(int first, int last, int[] cuts)
        {
            var bounds = new List<(int, int)>();
            var begin = first;
            foreach (var cut in cuts.Where(c => c > first && c <= last).Distinct().Order())
            {
                bounds.Add((begin, cut - 1));
                begin = cut;
            }
            bounds.Add((begin, last));
            return bounds;
        }
    }

    /// <summary>A range cut at a rectangle: the rows above it, those it reaches (left of it, in it, right of it), those below.</summary>
    static IEnumerable<RangeRef> Cut(RangeRef range, RangeRef cut)
    {
        if (cut.Intersect(range) is not { } inner)
        {
            yield return range;
            yield break;
        }
        if (range.Row < inner.Row)
            yield return range with { LastRow = inner.Row - 1 };
        if (range.Column < inner.Column)
            yield return new RangeRef(inner.Row, range.Column, inner.LastRow, inner.Column - 1);
        yield return inner;
        if (range.LastColumn > inner.LastColumn)
            yield return new RangeRef(inner.Row, inner.LastColumn + 1, inner.LastRow, range.LastColumn);
        if (range.LastRow > inner.LastRow)
            yield return range with { Row = inner.LastRow + 1 };
    }

    /// <summary>The references of a formula.</summary>
    internal static IEnumerable<RefNode> References(Node root)
    {
        var stack = new Stack<Node>();
        stack.Push(root);
        while (stack.TryPop(out var node))
        {
            switch (node)
            {
                case RefNode reference:
                    yield return reference;
                    break;
                case BinaryNode binary:
                    stack.Push(binary.Right);
                    stack.Push(binary.Left);
                    break;
                case UnaryNode unary:
                    stack.Push(unary.Operand);
                    break;
                case PostfixNode postfix:
                    stack.Push(postfix.Operand);
                    break;
                case ParenNode paren:
                    stack.Push(paren.Inner);
                    break;
                case FunctionNode function:
                    foreach (var argument in function.Arguments)
                        stack.Push(argument);
                    break;
                case CallNode call:
                    stack.Push(call.Target);
                    foreach (var argument in call.Arguments)
                        stack.Push(argument);
                    break;
            }
        }
    }

    /// <summary>Rectangles side by side that make one rectangle are joined.</summary>
    internal static List<RangeRef> Merge(List<RangeRef> ranges)
    {
        var merged = true;
        while (merged && ranges.Count > 1)
        {
            merged = false;
            for (var i = 0; i < ranges.Count && !merged; i++)
            {
                for (var j = i + 1; j < ranges.Count; j++)
                {
                    var (a, b) = (ranges[i], ranges[j]);
                    RangeRef? joined = null;
                    if (a.Column == b.Column && a.LastColumn == b.LastColumn && (a.LastRow + 1 == b.Row || b.LastRow + 1 == a.Row))
                        joined = a.Union(b);
                    else if (a.Row == b.Row && a.LastRow == b.LastRow && (a.LastColumn + 1 == b.Column || b.LastColumn + 1 == a.Column))
                        joined = a.Union(b);
                    if (joined is { } union)
                    {
                        ranges[i] = union;
                        ranges.RemoveAt(j);
                        merged = true;
                        j = i;
                    }
                }
            }
        }
        return ranges;
    }
}
