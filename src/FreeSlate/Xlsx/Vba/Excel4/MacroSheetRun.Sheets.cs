using FreeSlate.Vba;
using FreeSlate.Xlsx.Styles;
using static FreeSlate.Xlsx.Vba.MemberCalls;

namespace FreeSlate.Xlsx.Vba;

// More commands of macro sheets for cells, sheets and data: outlines, styles, filters, subtotals, texts in columns, pages, scenarios, arrows, notes. Each of them has a member of today's objects behind it.
sealed partial class MacroSheetRun
{
    const string SheetCommands = "APPLY.NAMES AUTO.OUTLINE CLEAR.OUTLINE OUTLINE DEMOTE PROMOTE SHOW.DETAIL SHOW.LEVELS CONSOLIDATE DEFINE.STYLE DELETE.STYLE MERGE.STYLES FILL.AUTO FILL.GROUP FILTER FILTER.ADVANCED "
        + "FILTER.SHOW.ALL FORMAT.AUTO JUSTIFY LIST.NAMES PARSE TEXT.TO.COLUMNS PAGE.SETUP PASTE.LINK SET.PAGE.BREAK REMOVE.PAGE.BREAK SET.PRINT.AREA SET.PRINT.TITLES STANDARD.WIDTH SUBTOTAL.CREATE SUBTOTAL.REMOVE "
        + "SCENARIO.ADD SCENARIO.CELLS SCENARIO.DELETE SCENARIO.EDIT SCENARIO.MERGE SCENARIO.SHOW SCENARIO.SHOW.NEXT SCENARIO.SUMMARY TRACER.CLEAR TRACER.DISPLAY TRACER.ERROR TRACER.NAVIGATE SET.DATABASE SET.CRITERIA "
        + "SET.EXTRACT EXTRACT DATA.FIND DATA.FIND.NEXT DATA.FIND.PREV DATA.DELETE ACTIVE.CELL.FONT FONT STYLE FORMULA.FIND.NEXT FORMULA.FIND.PREV UNLOCKED.NEXT UNLOCKED.PREV SHEET.BACKGROUND DELETE.NOTE HIDEALL.NOTES "
        + "HIDECURR.NOTE SHOW.ACTIVE.CELL SPELLING";

    /// <summary>The functions of CONSOLIDATE by their numbers.</summary>
    static readonly int[] consolidations = [-4106, -4113, -4112, -4136, -4139, -4149, -4155, -4156, -4157, -4164, -4165];

    VbaObject FrontSheet => excel.ObjectOf(Front);

    /// <summary>The cells an argument gives, or its value where it is something else; Missing where it is left out.</summary>
    static async ValueTask<VbaValue> CellsOr(Arguments a, int index) => a.Has(index) ? await a.At(index) is { AsObject: RangeObject } cells ? cells : await a.Cells(index) : VbaValue.Missing;

    async ValueTask<VbaValue?> SheetCommandAsync(string name, Arguments a)
    {
        switch (name)
        {
            // ---- Names and outlines
            case "APPLY.NAMES":
                // name_array, ignore, use_rowcol, omit_col, omit_row, order_num, append_last
                await Do(Selection(), "ApplyNames", a.Has(0) ? await a.Value(0) : VbaValue.Missing, await a.Flag(1, true), await a.Flag(2, true), await a.Flag(3, true), await a.Flag(4, true), await a.Whole(5, 1), await a.Flag(6));
                return true;
            case "LIST.NAMES":
                await Do(ActiveCell(), "ListNames");
                return true;
            case "AUTO.OUTLINE":
                await Do(Selection(), "AutoOutline");
                return true;
            case "CLEAR.OUTLINE":
                await Do(Selection(), "ClearOutline");
                return true;
            case "OUTLINE":
                {
                    // auto_styles, row_dir, col_dir, create_apply: sums below, sums to the right; 1 makes an outline, 2 gives its styles
                    var outline = Part(FrontSheet, "Outline");
                    await PutEach(outline, a, 0, "AutomaticStyles");
                    if (a.Has(1))
                        await Put(outline, "SummaryRow", await a.Flag(1) ? 1 : 0);
                    if (a.Has(2))
                        await Put(outline, "SummaryColumn", await a.Flag(2) ? -4152 : -4131);
                    if (a.Has(3))
                        await Do(Selection(), await a.Whole(3) == 2 ? "ApplyOutlineStyles" : "AutoOutline");
                    return true;
                }
            case "DEMOTE" or "PROMOTE":
                await Do(Part(Selection(), await a.Whole(0, 1) == 2 ? "EntireColumn" : "EntireRow"), name == "DEMOTE" ? "Group" : "Ungroup");
                return true;
            case "SHOW.DETAIL":
                {
                    // rowcol (3: the active cell), rowcol_num, expand (turned round where it is left out), show_field
                    var way = await a.Whole(0, 1);
                    var line = way == 3 ? ActiveCell() : Part(Part(FrontSheet, way == 2 ? "Columns" : "Rows"), "Item", await a.Whole(1));
                    await Put(line, "ShowDetail", a.Has(2) ? await a.Flag(2) : !line.Call("ShowDetail").ToBoolean());
                    return true;
                }
            case "SHOW.LEVELS":
                if (!a.Has(0) && !a.Has(1))
                    throw ExcelErrors.Invalid();
                await Do(Part(FrontSheet, "Outline"), "ShowLevels", a.Has(0) ? await a.Whole(0) : VbaValue.Missing, a.Has(1) ? await a.Whole(1) : VbaValue.Missing);
                return true;

            // ---- Data
            case "CONSOLIDATE":
                {
                    // source_refs, function_num, top_row, left_col, create_links
                    // Without a function the one of the last time (measured).
                    var function = a.Has(1) ? await a.Whole(1) : Array.IndexOf(consolidations, FrontSheet.Call("ConsolidationFunction").ToInt32()) is >= 0 and var last ? last + 1 : 9;
                    await Do(Selection(), "Consolidate", a.Has(0) ? await a.Value(0) : VbaValue.Missing, function is >= 1 and <= 11 ? consolidations[function - 1] : throw ExcelErrors.Invalid(), await a.Flag(2), await a.Flag(3), await a.Flag(4));
                    return true;
                }
            case "FILL.AUTO":
                {
                    // destination_ref, copy_only: 0 as usual, 1 copies, 2 series, 3 formats, 4 values, 5 days, 6 weekdays, 7 months, 8 years, 9 linear, 10 growth; others copy (measured)
                    var (from, into) = (Selection(), await a.Cells(0));
                    if (from.Area == into.Area)
                        return VbaValue.Error(2023);
                    var kind = a.Has(1) && await a.Value(1) is { IsNumber: false } copies ? copies.ToBoolean() ? 1 : 0 : await a.Whole(1);
                    await Do(from, "AutoFill", into, kind is >= 0 and <= 10 ? kind : 1);
                    // What was filled is selected then (measured).
                    await Do(into, "Select");
                    return true;
                }
            case "FILL.GROUP":
                await Do(Part(Window, "SelectedSheets"), "FillAcrossSheets", Selection(), await a.Whole(0, 1) switch { 1 => -4104, 2 => 2, 3 => -4122, _ => throw ExcelErrors.Invalid() });
                return true;
            case "FILTER":
                // field_num, criteria1, operation, criteria2; nothing switches the arrows on or off
                if (!a.Has(0))
                    await Do(Selection(), "AutoFilter");
                else if (!a.Has(1))
                    await Do(Selection(), "AutoFilter", await a.Whole(0));
                else
                    await Do(Selection(), "AutoFilter", await a.Whole(0), await a.Value(1), await a.Whole(2, 1), a.Has(3) ? await a.Value(3) : VbaValue.Missing);
                return true;
            case "FILTER.ADVANCED":
                // operation, list_ref, criteria_ref, copy_ref, unique
                await Do(await a.Cells(1), "AdvancedFilter", await a.Whole(0, 1), await CellsOr(a, 2), await CellsOr(a, 3), await a.Flag(4));
                return true;
            case "FILTER.SHOW.ALL":
                await Do(FrontSheet, "ShowAllData");
                return true;
            case "SUBTOTAL.CREATE":
                {
                    // at_change_in, function_num, total, replace, pagebreaks, summary_below
                    var function = await a.Whole(1, 1);
                    var total = await a.Value(2);
                    // The list around the selection, with the totals it has (measured).
                    await Do(Part(Selection(), "CurrentRegion"), "Subtotal", await a.Whole(0, 1), function is >= 1 and <= 11 ? functions[function] : throw ExcelErrors.Invalid(), total.IsArray ? total : VbaValue.Array(VbaArray.Of(total)), await a.Flag(3, true),
                        await a.Flag(4), await a.Flag(5, true) ? 1 : 0);
                    return true;
                }
            case "SUBTOTAL.REMOVE":
                await Do(Part(Selection(), "CurrentRegion"), "RemoveSubtotal");
                return true;
            case "JUSTIFY":
                await Do(Selection(), "Justify");
                return true;
            case "PARSE":
                {
                    // Without a pattern one is guessed by the blanks of the first text; there is none without blanks (measured).
                    var pattern = a.Has(0) ? await a.Text(0) : Bracketed(First(Selection()).Call("Text").ToText()) ?? throw ExcelErrors.Invalid();
                    await Do(Selection(), "Parse", pattern, await CellsOr(a, 1));
                    return true;
                }
            case "TEXT.TO.COLUMNS":
                {
                    // destination_ref, data_type, text_delim, consecutive_delim, tab, semicolon, comma, space, other, other_char, field_info
                    var given = new List<VbaValue> { await CellsOr(a, 0), await a.Whole(1, 1), await a.Whole(2, 1) switch { 2 => 2, 3 => -4142, _ => 1 } };
                    // What is not said is as it was the last time (measured).
                    var marks = excel.SplitMarks;
                    for (var i = 3; i < 9; i++)
                        given.Add(marks[i - 3] = await a.Flag(i, marks[i - 3]));
                    given.Add(a.Has(9) ? await a.Text(9) : VbaValue.Missing);
                    given.Add(a.Has(10) ? await a.Value(10) : VbaValue.Missing);
                    await Do(Selection(), "TextToColumns", [.. given]);
                    return true;
                }
            case "PASTE.LINK":
                await Do(FrontSheet, "Paste", VbaValue.Missing, true);
                return true;
            case "SET.DATABASE" or "SET.CRITERIA" or "SET.EXTRACT":
                {
                    var cells = Selection();
                    Front.Workbook.Names.Set("_xlnm." + (name[4] + name[5..].ToLowerInvariant()), cells.Sheet.Absolute(cells.Area), cells.Sheet);
                    return true;
                }
            case "EXTRACT":
                await Do(DataRange("Database"), "AdvancedFilter", 2, DataRange("Criteria"), DataRange("Extract"), await a.Flag(0));
                return true;
            case "DATA.FIND" or "DATA.FIND.NEXT" or "DATA.FIND.PREV":
                {
                    if (name == "DATA.FIND" && a.Has(0) && !await a.Flag(0))
                        return true;
                    var data = DataRange("Database");
                    var rows = Matching(data);
                    var at = ActiveCell().Area.First.Row;
                    int? found = name == "DATA.FIND.PREV" ? rows.Where(r => r < at).Select(r => (int?)r).LastOrDefault() : rows.Where(r => r > at || name == "DATA.FIND" && r == at).Select(r => (int?)r).FirstOrDefault();
                    if (found is not { } row)
                        return false;
                    await Do(new RangeObject(data.Sheet, new RangeRef(row, data.Area.First.Column, row, data.Area.Last.Column)), "Select");
                    return true;
                }
            case "DATA.DELETE":
                {
                    var data = DataRange("Database");
                    foreach (var row in Matching(data).Reverse<int>())
                        await Do(new RangeObject(data.Sheet, new RangeRef(row, data.Area.First.Column, row, data.Area.Last.Column)), "Delete", -4162);
                    return true;
                }

            // ---- Styles and looks
            case "FORMAT.AUTO":
                {
                    // format_num, number, font, alignment, border, pattern, width
                    var number = await a.Whole(0, 1);
                    var given = new List<VbaValue> { number switch { 0 => -4142, 18 => -4154, >= 1 and <= 17 => number, _ => throw ExcelErrors.Invalid() } };
                    for (var i = 1; i < 7; i++)
                        given.Add(await a.Flag(i, true));
                    await Do(Selection(), "AutoFormat", [.. given]);
                    return true;
                }
            case "DEFINE.STYLE":
                await DefineStyleAsync(a);
                return true;
            case "DELETE.STYLE":
                await Do(Part(Part(new WorkbookObject(FrontBook), "Styles"), "Item", await a.Text(0)), "Delete");
                return true;
            case "MERGE.STYLES":
                await Do(Part(new WorkbookObject(FrontBook), "Styles"), "Merge", new WorkbookObject(Book(await a.Text(0))));
                return true;
            case "FONT":
                await PutEach(NormalFont(), a, 0, "Name", "Size");
                return true;
            case "STYLE":
                await PutEach(Part(Target(), "Font"), a, 0, "Bold", "Italic");
                return true;
            case "ACTIVE.CELL.FONT":
                {
                    // as FONT.PROPERTIES, then normal, background, start_char, char_count
                    var letters = a.Has(12) || a.Has(13) ? Part(ActiveCell(), "Characters", await a.Whole(12, 1), a.Has(13) ? await a.Whole(13) : VbaValue.Missing) : ActiveCell();
                    await FontAsync(Part(letters, "Font"), a, 0, true);
                    return true;
                }
            case "STANDARD.WIDTH":
                await Put(FrontSheet, "StandardWidth", await a.Number(0));
                return true;
            case "SHEET.BACKGROUND":
                await Do(FrontSheet, "SetBackgroundPicture", await a.Text(0));
                return true;

            // ---- Pages
            case "PAGE.SETUP":
                await PageSetupAsync(a);
                return true;
            case "SET.PRINT.AREA":
                await Put(Part(FrontSheet, "PageSetup"), "PrintArea", await IsNothing(a, 0) ? "" : AreaText(a.Has(0) ? await a.Cells(0) : Selection()));
                return true;
            case "SET.PRINT.TITLES":
                {
                    // titles_for_cols_ref: the rows above each page; titles_for_rows_ref: the columns beside it. "" takes them away, what is left out stays.
                    var page = Part(FrontSheet, "PageSetup");
                    foreach (var (index, member, lines) in new[] { (0, "PrintTitleRows", "EntireRow"), (1, "PrintTitleColumns", "EntireColumn") })
                    {
                        if (a.Has(index))
                            await Put(page, member, await IsNothing(a, index) ? "" : AreaText((RangeObject)Part(await a.Cells(index), lines)));
                    }
                    return true;
                }
            case "SET.PAGE.BREAK" or "REMOVE.PAGE.BREAK":
                {
                    // Above and to the left of the active cell; whole rows or columns have one of them.
                    var cells = Selection();
                    var breaks = name == "SET.PAGE.BREAK" ? -4135 : -4142;
                    if (cells.Area.First.Row > 0 && cells.Area.Rows < Grid.Rows)
                        await Put(Part(ActiveCell(), "EntireRow"), "PageBreak", breaks);
                    if (cells.Area.First.Column > 0 && cells.Area.Columns < Grid.Columns)
                        await Put(Part(ActiveCell(), "EntireColumn"), "PageBreak", breaks);
                    return true;
                }

            // ---- Scenarios
            case "SCENARIO.CELLS":
                excel.ScenarioCells[Front] = (await a.Cells(0)).Area;
                return true;
            case "SCENARIO.ADD":
                {
                    // scen_name, value_array, changing_ref, scen_comment, locked, hidden
                    var changing = a.Has(2) ? await a.Cells(2) : excel.ScenarioCells.TryGetValue(Front, out var kept) ? new RangeObject(Front, kept) : (RangeObject)Part(Part(FrontSheet, "Scenarios", 1), "ChangingCells");
                    await Do(Part(FrontSheet, "Scenarios"), "Add", await a.Text(0), changing, a.Has(1) ? await a.Value(1) : VbaValue.Missing, a.Has(3) ? await a.Text(3) : VbaValue.Missing, await a.Flag(4, true), await a.Flag(5));
                    return true;
                }
            case "SCENARIO.DELETE" or "SCENARIO.SHOW":
                await Do(Part(FrontSheet, "Scenarios", await a.Text(0)), name == "SCENARIO.SHOW" ? "Show" : "Delete");
                if (name == "SCENARIO.SHOW")
                    excel.ShownScenarios[Front] = await a.Text(0);
                return true;
            case "SCENARIO.SHOW.NEXT":
                {
                    var all = Part(FrontSheet, "Scenarios");
                    var count = all.Call("Count").ToInt32();
                    if (count == 0)
                        throw ExcelErrors.Invalid();
                    var before = Enumerable.Range(1, count).FirstOrDefault(i => Part(all, "Item", i).Call("Name").ToText() == excel.ShownScenarios.GetValueOrDefault(Front));
                    var next = Part(all, "Item", before % count + 1);
                    await Do(next, "Show");
                    excel.ShownScenarios[Front] = next.Call("Name").ToText();
                    return true;
                }
            case "SCENARIO.EDIT":
                {
                    // scen_name, new_scenname, value_array, changing_ref, scen_comment, locked, hidden
                    var scenario = Part(FrontSheet, "Scenarios", await a.Text(0));
                    if (a.Has(2) || a.Has(3))
                        await Do(scenario, "ChangeScenario", a.Has(3) ? await a.Cells(3) : Part(scenario, "ChangingCells"), a.Has(2) ? await a.Value(2) : VbaValue.Missing);
                    await PutEach(scenario, a, 1, "Name", "", "", "Comment", "Locked", "Hidden");
                    return true;
                }
            case "SCENARIO.MERGE":
                await Do(Part(FrontSheet, "Scenarios"), "Merge", excel.ObjectOf(Sheet(await a.Text(0))));
                return true;
            case "SCENARIO.SUMMARY":
                await Do(Part(FrontSheet, "Scenarios"), "CreateSummary", await a.Whole(1, 1) == 2 ? -4148 : 1, await CellsOr(a, 0));
                return true;

            // ---- Arrows
            case "TRACER.CLEAR":
                await Do(FrontSheet, "ClearArrows");
                return true;
            case "TRACER.DISPLAY":
                await Do(ActiveCell(), await a.Flag(0, true) ? "ShowPrecedents" : "ShowDependents", !await a.Flag(1, true));
                return true;
            case "TRACER.ERROR":
                await Do(ActiveCell(), "ShowErrors");
                return true;
            case "TRACER.NAVIGATE":
                await Do(ActiveCell(), "NavigateArrow", await a.Flag(0, true), await a.Whole(1, 1), await a.Whole(2, 1));
                return true;

            // ---- Finding, notes
            case "FORMULA.FIND.NEXT" or "FORMULA.FIND.PREV":
                if (Part(FrontSheet, "Cells").Call(name == "FORMULA.FIND.NEXT" ? "FindNext" : "FindPrevious", ActiveCell()).AsObject is not { } hit)
                    return false;
                await Do(hit, "Select");
                return true;
            case "UNLOCKED.NEXT" or "UNLOCKED.PREV":
                {
                    // Only on a sheet that is protected (measured).
                    if (!Front.IsProtected)
                        return true;
                    if (Front.UsedRange is not { } used)
                        return false;
                    var (here, forward) = (ActiveCell().Area.First, name == "UNLOCKED.NEXT");
                    var cells = used.Rows * (long)used.Columns > 1 << 20 ? [] : Enumerable.Range(0, used.Rows * used.Columns).Select(i => new CellRef(used.First.Row + i / used.Columns, used.First.Column + i % used.Columns))
                        .Where(c => !Front.Style(c.Row, c.Column).Protection.Locked).ToList();
                    if (cells.Count == 0)
                        return false;
                    bool Behind(CellRef c) => (c.Row, c.Column).CompareTo((here.Row, here.Column)) > 0;
                    var to = forward ? cells.Exists(Behind) ? cells.Find(Behind) : cells[0] : cells.FindLastIndex(c => !Behind(c) && c != here) is >= 0 and var last ? cells[last] : cells[^1];
                    await Do(new RangeObject(Front, new RangeRef(to)), "Select");
                    return true;
                }
            case "SHOW.ACTIVE.CELL":
                await Do(ActiveCell(), "Show");
                return true;
            case "DELETE.NOTE":
                await Do(Selection(), "ClearComments");
                return true;
            case "HIDECURR.NOTE":
                if (ActiveCell().Call("Comment").AsObject is { } note)
                    await Put(note, "Visible", !note.Call("Visible").ToBoolean());
                return true;
            case "HIDEALL.NOTES":
                {
                    var notes = Part(FrontSheet, "Comments");
                    var all = Enumerable.Range(1, notes.Call("Count").ToInt32()).Select(i => Part(notes, "Item", i)).ToList();
                    var show = all.Exists(n => !n.Call("Visible").ToBoolean());
                    foreach (var one in all)
                        await Put(one, "Visible", show);
                    return true;
                }
            case "SPELLING":
                await Do(Part(FrontSheet, "Cells"), "CheckSpelling", a.Has(0) ? await a.Text(0) : VbaValue.Missing, await a.Flag(1), await a.Flag(2, true));
                return true;
            default:
                return null;
        }
    }

    /// <summary>The font of the style all cells begin with.</summary>
    VbaObject NormalFont() => Part(Part(Part(new WorkbookObject(FrontBook), "Styles"), "Item", "Normal"), "Font");

    /// <summary>Whether an argument is an empty text, which takes something away.</summary>
    static async ValueTask<bool> IsNothing(Arguments a, int index) => a.Has(index) && await a.At(index) is { IsText: true } text && text.ToText().Length == 0;

    static string AreaText(RangeObject cells) => string.Join(',', cells.Areas.Select(area => cells.Sheet.Address(area)));

    /// <summary>The database, the criteria or the target of extracts, by the name commands gave it.</summary>
    RangeObject DataRange(string name)
    {
        var text = (Front.Workbook.Names.Find("_xlnm." + name, Front) ?? Front.Workbook.Names.Find(name, Front))?.Formula ?? throw ExcelErrors.Invalid();
        return CellsIn(ByNumbers(Now.Sheet, text.TrimStart('='))) ?? throw ExcelErrors.Invalid();
    }

    /// <summary>The rows of a database that meet its criteria.</summary>
    List<int> Matching(RangeObject data) => DataRange("Criteria") is var asked ? FreeSlate.Xlsx.Sorting.AdvancedFiltering.Matching(data.Sheet, data.Area, asked.Sheet, asked.Area) : [];

    /// <summary>DEFINE.STYLE: a style as the active cell is, with those of its parts that are said; or one part of it, by what the command for that part takes.</summary>
    async ValueTask DefineStyleAsync(Arguments a)
    {
        var styles = Part(new WorkbookObject(FrontBook), "Styles");
        var called = await a.Text(0);
        VbaObject? style = null;
        try
        {
            style = Part(styles, "Item", called);
        }
        catch (VbaException)
        {
            // It is a new one.
        }
        var part = a.Has(1) && (await a.Value(1)).IsNumber ? await a.Whole(1) : 0;
        if (part == 0 && style == null)
        {
            // The looks of the active cell, not only the style it has.
            var cell = ActiveCell().Area.First;
            FrontBook.AddNamedStyle(called, new FormatChange(), FormatParts.All, (Front, cell.Row, cell.Column));
            style = Part(styles, "Item", called);
        }
        style ??= (await Do(styles, "Add", called)).AsObject!;
        switch (part)
        {
            case 0:
                await PutEach(style, a, 1, "IncludeNumber", "IncludeFont", "IncludeAlignment", "IncludeBorder", "IncludePatterns", "IncludeProtection");
                break;
            case 2:
                await Put(style, "NumberFormat", await a.Text(2));
                break;
            case 3:
                await FontAsync(Part(style, "Font"), a, 2, false);
                break;
            case 4:
                await AlignAsync(style, a, 2);
                break;
            case 5:
                for (var i = 0; i < 4; i++)
                {
                    if (!a.Has(2 + i))
                        continue;
                    var number = await a.Whole(2 + i);
                    var border = Part(Part(style, "Borders"), "Item", i switch { 0 => -4131, 1 => -4152, 2 => -4160, _ => -4107 });
                    await Put(border, "LineStyle", number == 0 ? -4142 : Line(number).Style);
                    if (number == 0)
                        continue;
                    await Put(border, "Weight", Line(number).Weight);
                    if (a.Has(6 + i))
                        await Put(border, "ColorIndex", Color(await a.Whole(6 + i)));
                }
                break;
            case 6:
                await PatternAsync(Part(style, "Interior"), a, 2);
                break;
            case 7:
                await PutEach(style, a, 2, "Locked", "FormulaHidden");
                break;
            default:
                throw ExcelErrors.Invalid();
        }
    }

    /// <summary>PAGE.SETUP: the pages of a sheet, or of a chart sheet, which has a size of its chart instead of headings and lines. Margins are in inches.</summary>
    async ValueTask PageSetupAsync(Arguments a)
    {
        var isChart = OpenChart != null;
        var page = isChart ? Part(OpenChart!, "PageSetup") : Part(FrontSheet, "PageSetup");
        for (var i = 0; i < 2; i++)
        {
            if (!a.Has(i))
                continue;
            var where = i == 0 ? "Header" : "Footer";
            var (left, center, right) = HeaderParts(await a.Text(i));
            await Put(page, "Left" + where, left);
            await Put(page, "Center" + where, center);
            await Put(page, "Right" + where, right);
        }
        async ValueTask Margin(int index, string member)
        {
            if (a.Has(index))
                await Put(page, member, await a.Number(index) * 72);
        }
        await Margin(2, "LeftMargin");
        await Margin(3, "RightMargin");
        await Margin(4, "TopMargin");
        await Margin(5, "BottomMargin");
        // From here on a chart has one place less.
        var next = 6;
        if (isChart)
        {
            if (a.Has(next))
                await Put(page, "ChartSize", await a.Whole(next) switch { 1 => 1, 2 => 2, _ => 3 });
            next++;
        }
        else
        {
            await PutEach(page, a, next, "PrintHeadings", "PrintGridlines");
            next += 2;
        }
        await PutEach(page, a, next, "CenterHorizontally", "CenterVertically", "Orientation", "PaperSize");
        next += 4;
        if (a.Has(next))
        {
            var scale = await a.Value(next);
            if (scale.IsArray && scale.AsArray is { Length: 2 } pages)
            {
                await Put(page, "Zoom", false);
                await Put(page, "FitToPagesWide", pages.ElementAt(0) is { IsNumber: true } wide ? wide : false);
                await Put(page, "FitToPagesTall", pages.ElementAt(1) is { IsNumber: true } tall ? tall : false);
            }
            else if (!scale.IsNumber)
            {
                await Put(page, "Zoom", false);
                await Put(page, "FitToPagesWide", 1);
                await Put(page, "FitToPagesTall", 1);
            }
            else
                await Put(page, "Zoom", scale);
        }
        next++;
        if (a.Has(next))
            await Put(page, "FirstPageNumber", (await a.Value(next)) is { IsNumber: true } number ? number : throw ExcelErrors.Invalid());
        next++;
        if (!isChart)
        {
            if (a.Has(next))
                await Put(page, "Order", await a.Whole(next));
            next++;
        }
        await PutEach(page, a, next, "BlackAndWhite");
        if (a.Has(next + 1))
            await Put(page, "PrintQuality", await a.Value(next + 1));
        await Margin(next + 2, "HeaderMargin");
        await Margin(next + 3, "FooterMargin");
        if (isChart)
            await PutEach(page, a, next + 4, "Draft");
        else
            await PutEach(page, a, next + 4, "PrintNotes", "Draft");
    }

    /// <summary>The parts of a header: what stands behind &amp;L, &amp;C and &amp;R; without them it stands in the middle.</summary>
    static (string Left, string Center, string Right) HeaderParts(string text)
    {
        var parts = new System.Text.StringBuilder[] { new(), new(), new() };
        var at = 1;
        for (var i = 0; i < text.Length; i++)
        {
            if (text[i] == '&' && i + 1 < text.Length)
            {
                var code = char.ToUpperInvariant(text[i + 1]);
                if (code is 'L' or 'C' or 'R')
                    at = code switch { 'L' => 0, 'C' => 1, _ => 2 };
                else
                    parts[at].Append(text, i, 2);
                i++;
                continue;
            }
            parts[at].Append(text[i]);
        }
        return (parts[0].ToString(), parts[1].ToString(), parts[2].ToString());
    }

    /// <summary>SCENARIO.GET: the names, the changing cells, the result cells, the values, the comment, whether it is locked or hidden, and who made it.</summary>
    async ValueTask<VbaValue> ScenarioFactAsync(Arguments a)
    {
        var all = Part(FrontSheet, "Scenarios");
        var count = all.Call("Count").ToInt32();
        if (count == 0)
            return VbaValue.Error(2042);
        var number = await a.Whole(0, 1);
        switch (number)
        {
            case 1:
                return Across([.. Enumerable.Range(1, count).Select(i => Part(all, "Item", i).Call("Name"))]);
            case 3:
                // The cells of the results, which only a summary knows.
                return VbaValue.Error(2023);
            case 4:
                {
                    // The values of all scenarios, each on a line of its own (measured: a name does not matter).
                    var lines = Enumerable.Range(1, count).Select(i => Part(all, "Item", i).Call("Values").AsArray).Select(v => v == null ? [] : Enumerable.Range(0, v.Length).Select(v.ElementAt).ToArray()).ToList();
                    var table = new VbaArray(VbaKind.Variant, (1, lines.Count), (1, Math.Max(1, lines.Max(l => l.Length))));
                    for (var row = 0; row < lines.Count; row++)
                    {
                        for (var column = 0; column < table.Upper(1); column++)
                            table[row + 1, column + 1] = column < lines[row].Length ? lines[row][column] : VbaValue.Error(2042);
                    }
                    return VbaValue.Array(table);
                }
        }
        var one = Part(all, "Item", a.Has(1) ? await a.Text(1) : 1);
        return number switch
        {
            2 => (RangeObject)Part(one, "ChangingCells") is var cells ? cells.Sheet.Address(cells.Area, true, true) : VbaValue.Error(2042),
            5 => one.Call("Comment"),
            6 => one.Call("Locked"),
            7 => one.Call("Hidden"),
            8 => excel.Object.Call("UserName"),
            _ => VbaValue.Error(2042),
        };
    }

    /// <summary>A pattern for PARSE by the blanks of a text: "ab  12" gives "[ab  ][12]"; null for a text without blanks.</summary>
    static string? Bracketed(string text)
    {
        var made = new System.Text.StringBuilder();
        for (var i = 0; i < text.Length; i++)
        {
            if (i == 0 || text[i] != ' ' && text[i - 1] == ' ')
                made.Append(i == 0 ? "[" : "][");
            made.Append(text[i]);
        }
        return text.Contains(' ') ? made.Append(']').ToString() : null;
    }
}
