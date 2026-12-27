using FreeSlate.Vba;
using static FreeSlate.Xlsx.Vba.MemberCalls;

namespace FreeSlate.Xlsx.Vba;

// The commands of macro sheets for the program around the sheets: what macros run when something happens, links, options, windows, sheets of a workbook as a whole, dialogs for files.
sealed partial class MacroSheetRun
{
    const string ProgramCommands = "TRAVERSE.NOTES ON.DATA ON.DOUBLECLICK ON.ENTRY ON.RECALC ON.SHEET ON.WINDOW ON.KEY ON.TIME CUSTOM.UNDO CUSTOM.REPEAT CANCEL.KEY OPEN.LINKS CHANGE.LINK UPDATE.LINK OPTIONS.CALCULATION OPTIONS.EDIT "
        + "OPTIONS.GENERAL OPTIONS.VIEW OPTIONS.TRANSITION OPTIONS.LISTS.ADD OPTIONS.LISTS.DELETE VIEW.DEFINE VIEW.DELETE VIEW.SHOW WINDOW.TITLE APP.TITLE APP.MOVE APP.SIZE APP.MAXIMIZE APP.MINIMIZE APP.RESTORE "
        + "FULL.SCREEN SPLIT UNHIDE ARRANGE.ALL NEW.WINDOW WORKBOOK.OPTIONS WORKBOOK.SCROLL WORKBOOK.TAB.SPLIT WORKBOOK.ADD WORKBOOK.NEW WORKGROUP SELECT.ALL UNGROUP.SHEETS EDIT.COLOR COLOR.PALETTE SUMMARY.INFO HELP "
        + "SPELLING.CHECK SAVE.DIALOG OPEN.DIALOG OPEN.TEXT SAVE.WORKBOOK SAVE.COPY.AS CLEAR.PRINT.AREA RM.PRINT.AREA ADD.PRINT.AREA DATA.FORM DELETE.ARROW EDIT.OBJECT EDIT.REPEAT FIND.FILE FUNCTION.WIZARD MACRO.OPTIONS AUTOCORRECT PASTE.PICTURE PASTE.PICTURE.LINK "
        + "PROTECT.REVISIONS UNPROTECT.REVISIONS STANDARD.FONT PIVOT.TABLE.CHART OPTIONS.SAVE OPTIONS.SPELL SHOW.INFO SHORT.MENUS ENABLE.TIPWIZARD SET.UPDATE.STATUS TAB.ORDER CONSTRAIN.NUMERIC PICKLIST";

    async ValueTask<VbaValue?> ProgramCommandAsync(string name, Arguments a)
    {
        var program = excel.Object;
        switch (name)
        {
            // ---- What runs when something happens; without a macro nothing does any more. For a sheet that is not there nothing is done (measured).
            case "ON.DATA" or "ON.DOUBLECLICK" or "ON.ENTRY" or "ON.RECALC" or "ON.SHEET" when a.Has(0) && SheetOrNull(await a.Text(0)) == null:
                return true;
            case "ON.DATA" or "ON.DOUBLECLICK" or "ON.ENTRY" or "ON.RECALC":
                await Put(a.Has(0) ? excel.ObjectOf(Sheet(await a.Text(0))) : program, name switch { "ON.DATA" => "OnData", "ON.DOUBLECLICK" => "OnDoubleClick", "ON.ENTRY" => "OnEntry", _ => "OnCalculate" }, a.Has(1) ? Called(await a.At(1)) : "");
                return true;
            case "ON.SHEET":
                await Put(a.Has(0) ? excel.ObjectOf(Sheet(await a.Text(0))) : program, await a.Flag(2, true) ? "OnSheetActivate" : "OnSheetDeactivate", a.Has(1) ? Called(await a.At(1)) : "");
                return true;
            case "ON.WINDOW":
                await Put(a.Has(0) ? new WindowObject(Book(await a.Text(0))) : program, "OnWindow", a.Has(1) ? Called(await a.At(1)) : "");
                return true;
            case "ON.KEY":
                await Do(program, "OnKey", await a.Text(0), a.Has(1) ? Called(await a.At(1)) : VbaValue.Missing);
                return true;
            case "ON.TIME":
                await Do(program, "OnTime", await a.Value(0), Called(await a.At(1)), a.Has(2) ? (await a.Value(0)).ToDouble() + await a.Number(2) : VbaValue.Missing, await a.Flag(3, true));
                return true;
            case "CUSTOM.UNDO" or "CUSTOM.REPEAT":
                await Do(program, name == "CUSTOM.UNDO" ? "OnUndo" : "OnRepeat", await a.Text(1), a.Has(0) ? Called(await a.At(0)) : "");
                return true;
            case "CANCEL.KEY":
                await Put(program, "EnableCancelKey", !await a.Flag(0) ? 0 : a.Has(1) ? 2 : 1);
                return true;

            // ---- Links
            case "OPEN.LINKS":
                for (var i = 0; i < 12 && a.Has(i); i++)
                {
                    var named = await a.Value(i);
                    if (!named.IsText && !named.IsArray)
                        break;
                    foreach (var one in named.AsArray is { } several ? Enumerable.Range(0, several.Length).Select(several.ElementAt) : [named])
                        await Do(new WorkbookObject(FrontBook), "OpenLinks", one, await a.Flag(12));
                }
                return true;
            case "CHANGE.LINK":
                await Do(new WorkbookObject(FrontBook), "ChangeLink", await a.Text(0), await a.Text(1), await a.Whole(2, 1));
                return true;
            case "UPDATE.LINK":
                await Do(new WorkbookObject(FrontBook), "UpdateLink", a.Has(0) ? await a.Value(0) : VbaValue.Missing, await a.Whole(1, 1));
                return true;

            // ---- Options
            case "OPTIONS.CALCULATION":
                {
                    // type_num, iter, max_num, max_change, update, precision, date_1904, calc_save, save_values, alt_exp, alt_form
                    if (a.Has(0))
                        await Put(program, "Calculation", await a.Whole(0) switch { 2 => 2, 3 => -4135, _ => -4105 });
                    await PutEach(program, a, 1, "Iteration", "MaxIterations", "MaxChange");
                    await PutEach(new WorkbookObject(FrontBook), a, 4, "UpdateRemoteReferences", "PrecisionAsDisplayed", "Date1904", "", "SaveLinkValues");
                    await PutEach(program, a, 7, "CalculateBeforeSave");
                    if (Front.Kind == SheetKind.Worksheet)
                        await PutEach(FrontSheet, a, 9, "TransitionExpEval", "TransitionFormEntry");
                    return true;
                }
            case "OPTIONS.EDIT":
                // incell_edit, drag_drop, alert, entermove, fixed, decimals, copy_objects, update_links, move_direction, autocomplete, animations
                await PutEach(program, a, 0, "EditDirectlyInCell", "CellDragAndDrop", "AlertBeforeOverwriting", "MoveAfterReturn", "FixedDecimal", "FixedDecimalPlaces", "CopyObjectsWithCells", "AskToUpdateLinks", "",
                    "EnableAutoComplete", "EnableAnimations");
                if (a.Has(8))
                    await Put(program, "MoveAfterReturnDirection", await a.Whole(8) switch { 2 => -4161, 3 => -4162, 4 => -4159, _ => -4121 });
                return true;
            case "OPTIONS.GENERAL":
                // r1c1_mode, dde_on, sum_info, tips, recent_files, old_menus, user_info, font_name, font_size, default_location, alternate_location, sheet_num, enable_under
                if (a.Has(0))
                    excel.ReferenceStyle = await a.Whole(0) == 2 ? ReferenceStyle.R1C1 : ReferenceStyle.A1;
                if (a.Has(1))
                    await Put(program, "IgnoreRemoteRequests", !await a.Flag(1));
                await PutEach(program, a, 2, "PromptForSummaryInfo", "", "DisplayRecentFiles", "", "UserName", "StandardFont", "StandardFontSize", "DefaultFilePath", "AltStartupPath", "SheetsInNewWorkbook");
                return true;
            case "OPTIONS.VIEW":
                {
                    // formula, status, notes, show_info, object_num, page_breaks, formulas, gridlines, color_num, headers, outline, zeros, hor_scroll, vert_scroll, sheet_tabs
                    await PutEach(program, a, 0, "DisplayFormulaBar", "DisplayStatusBar", "DisplayNoteIndicator");
                    if (a.Has(4))
                        await Put(new WorkbookObject(FrontBook), "DisplayDrawingObjects", await a.Whole(4) switch { 2 => 2, 3 => 3, _ => -4104 });
                    await PutEach(FrontSheet, a, 5, "DisplayPageBreaks");
                    await PutEach(Window, a, 6, "DisplayFormulas", "DisplayGridlines", "", "DisplayHeadings", "DisplayOutline", "DisplayZeros", "DisplayHorizontalScrollBar", "DisplayVerticalScrollBar", "DisplayWorkbookTabs");
                    if (a.Has(8))
                        await Put(Window, "GridlineColorIndex", Color(await a.Whole(8)));
                    return true;
                }
            case "OPTIONS.TRANSITION":
                // menu_key, menu_key_action, nav_keys, trans_eval, trans_entry
                await PutEach(program, a, 0, "TransitionMenuKey", "TransitionMenuKeyAction", "TransitionNavigKeys");
                await PutEach(FrontSheet, a, 3, "TransitionExpEval", "TransitionFormEntry");
                return true;
            case "OPTIONS.LISTS.ADD":
                await Do(program, "AddCustomList", await a.At(0), a.Has(1) ? await a.Flag(1) : VbaValue.Missing);
                return true;
            case "OPTIONS.LISTS.DELETE":
                await Do(program, "DeleteCustomList", await a.Whole(0));
                return true;
            case "SUMMARY.INFO":
                await PutEach(new WorkbookObject(FrontBook), a, 0, "Title", "Subject", "Author", "Keywords", "Comments");
                return true;
            case "EDIT.COLOR":
                {
                    // color_num, red, green, blue
                    int Part(int value) => Math.Clamp(value, 0, 255);
                    await PutAt(new WorkbookObject(FrontBook), "Colors", Part(await a.Whole(1)) + (Part(await a.Whole(2)) << 8) + (Part(await a.Whole(3)) << 16), await a.Whole(0));
                    return true;
                }
            case "COLOR.PALETTE":
                {
                    var book = new WorkbookObject(FrontBook);
                    if (await a.Text(0) is not { Length: > 0 } from)
                    {
                        await Do(book, "ResetColors");
                        return true;
                    }
                    var other = new WorkbookObject(Book(from));
                    for (var i = 1; i <= 56; i++)
                        await PutAt(book, "Colors", other.Call("Colors", i), i);
                    return true;
                }

            // ---- Views and windows
            case "VIEW.DEFINE":
                await Do(Part(new WorkbookObject(FrontBook), "CustomViews"), "Add", await a.Text(0), await a.Flag(1, true), await a.Flag(2, true));
                return true;
            case "VIEW.DELETE" or "VIEW.SHOW":
                await Do(Part(Part(new WorkbookObject(FrontBook), "CustomViews"), "Item", await a.Text(0)), name == "VIEW.SHOW" ? "Show" : "Delete");
                return true;
            case "WINDOW.TITLE":
                await Put(Window, "Caption", a.Has(0) ? await a.Text(0) : "");
                return true;
            case "APP.TITLE":
                await Put(program, "Caption", a.Has(0) ? await a.Text(0) : "");
                return true;
            case "APP.MOVE" or "APP.SIZE":
                await PutEach(program, a, 0, name == "APP.MOVE" ? ["Left", "Top"] : ["Width", "Height"]);
                return true;
            case "APP.MAXIMIZE" or "APP.MINIMIZE" or "APP.RESTORE":
                await Put(program, "WindowState", name switch { "APP.MAXIMIZE" => -4137, "APP.MINIMIZE" => -4140, _ => -4143 });
                return true;
            case "FULL.SCREEN":
                await Put(program, "DisplayFullScreen", a.Has(0) ? await a.Flag(0) : !program.Call("DisplayFullScreen").ToBoolean());
                return true;
            case "SPLIT":
                // col_split, row_split
                await PutEach(Window, a, 0, "SplitColumn", "SplitRow");
                return true;
            case "UNHIDE":
                await Put(new WindowObject(Book(await a.Text(0))), "Visible", true);
                return true;
            case "ARRANGE.ALL":
                await Do(Part(program, "Windows"), "Arrange", await a.Whole(0, 1) switch { 2 => -4128, 3 => -4166, 7 => 7, _ => 1 }, await a.Flag(1), await a.Flag(2), await a.Flag(3));
                return true;
            case "NEW.WINDOW":
                await Do(Window, "NewWindow");
                return true;

            // ---- Sheets of a workbook
            case "WORKBOOK.OPTIONS":
                if (a.Has(2))
                    await Put(excel.ObjectOf(Sheet(await a.Text(0))), "Name", await a.Text(2));
                return true;
            case "WORKBOOK.SCROLL":
                await Do(Window, "ScrollWorkbookTabs", a.Has(0) ? await a.Whole(0) : VbaValue.Missing, a.Has(1) ? await a.Flag(1) ? 1 : 0 : VbaValue.Missing);
                return true;
            case "WORKBOOK.TAB.SPLIT":
                await Put(Window, "TabRatio", await a.Number(0, 0.6));
                return true;
            case "WORKBOOK.ADD":
                {
                    // name_array, dest_book, position_num
                    var book = a.Has(1) ? Book(await a.Text(1)) : FrontBook;
                    var given = await a.Value(0);
                    var before = Math.Clamp(await a.Whole(2, book.Sheets.Count + 1), 1, book.Sheets.Count + 1);
                    foreach (var one in given.AsArray is { } several ? Enumerable.Range(0, several.Length).Select(several.ElementAt).ToArray() : [given])
                    {
                        var moved = excel.ObjectOf(Sheet(one.ToText()));
                        await Do(moved, "Move", before > book.Sheets.Count ? [VbaValue.Missing, excel.ObjectOf(book.Sheets[^1])] : [excel.ObjectOf(book.Sheets[before - 1])]);
                        before++;
                    }
                    return true;
                }
            case "WORKBOOK.NEW":
                await excel.InsertSheetAsync(FrontBook, SheetKind.Worksheet);
                return true;
            case "SELECT.ALL":
                await excel.SelectAsync(Shown());
                return true;
            case "UNGROUP.SHEETS":
                await excel.SelectAsync([Front]);
                return true;

            // ---- Help, words, files
            case "HELP":
                {
                    // The name of a file, and behind "!" the number of a topic.
                    var parts = (await a.Text(0)).Split('!');
                    await Do(program, "Help", parts[0].Length > 0 ? parts[0] : VbaValue.Missing, parts.Length > 1 && int.TryParse(parts[1], out var topic) ? topic : VbaValue.Missing);
                    return true;
                }
            case "SPELLING.CHECK":
                return await Do(program, "CheckSpelling", await a.Text(0), a.Has(1) ? await a.Text(1) : VbaValue.Missing, await a.Flag(2));
            case "OPEN.DIALOG":
                // file_filter, button_text, title, filter_index
                return await Do(program, "GetOpenFilename", a.Has(0) ? await a.Text(0) : VbaValue.Missing, await a.Whole(3, 1), a.Has(2) ? await a.Text(2) : VbaValue.Missing, a.Has(1) ? await a.Text(1) : VbaValue.Missing);
            case "SAVE.DIALOG":
                // init_filename, title, button_text, file_filter, filter_index
                return await Do(program, "GetSaveAsFilename", a.Has(0) ? await a.Text(0) : VbaValue.Missing, a.Has(3) ? await a.Text(3) : VbaValue.Missing, await a.Whole(4, 1), a.Has(1) ? await a.Text(1) : VbaValue.Missing,
                    a.Has(2) ? await a.Text(2) : VbaValue.Missing);
            case "OPEN.TEXT":
                {
                    // file_name, file_origin, start_row, file_type, text_qualifier, consecutive_delim, tab, semicolon, comma, space, other, other_char, field_info
                    var given = new List<VbaValue> { excel.WholePath(await a.Text(0)), await a.Whole(1, 2), await a.Whole(2, 1), await a.Whole(3, 1), await a.Whole(4, 1) switch { 2 => 2, 3 => -4142, _ => 1 } };
                    for (var i = 5; i < 11; i++)
                        given.Add(await a.Flag(i));
                    given.Add(a.Has(11) ? await a.Text(11) : VbaValue.Missing);
                    given.Add(a.Has(12) ? await a.Value(12) : VbaValue.Missing);
                    await Do(Part(program, "Workbooks"), "OpenText", [.. given]);
                    return true;
                }
            case "SAVE.WORKBOOK":
                return await CommandAsync("SAVE.AS", a);
            case "FIND.FILE":
                return await Do(program, "FindFile");

            // ---- Single ones
            case "CLEAR.PRINT.AREA" or "RM.PRINT.AREA":
                await Put(Part(FrontSheet, "PageSetup"), "PrintArea", "");
                return true;
            case "ADD.PRINT.AREA":
                // The cells selected are printed on pages of their own behind those printed so far.
                Front.SetPrintArea(string.Join(',', Front.PrintArea.Concat(Selection().Areas).Select(area => area.ToMarkup())));
                return true;
            case "SAVE.COPY.AS":
                await Do(Part(excel.Object, "ActiveWorkbook"), "SaveCopyAs", excel.WholePath(await a.Text(0)));
                return true;
            case "DATA.FORM":
                await Do(FrontSheet, "ShowDataForm");
                return true;
            case "DELETE.ARROW":
                await Do(Chosen(), "Delete");
                return true;
            case "EDIT.OBJECT":
                await Do(Chosen(), "Verb", await a.Whole(0, 1));
                return true;
            case "EDIT.REPEAT":
                await Do(program, "Repeat");
                return true;
            case "FUNCTION.WIZARD":
                await Do(ActiveCell(), "FunctionWizard");
                return true;
            case "MACRO.OPTIONS":
                {
                    // macro_name, description, menu_on, menu_text, shortcut_on, shortcut_key, function_category, status_bar_text, help_id, help_file: the order of today's member
                    var given = new VbaValue[Math.Min(a.Count, 10)];
                    for (var i = 0; i < given.Length; i++)
                        given[i] = a.Has(i) ? await a.Value(i) : VbaValue.Missing;
                    await Do(program, "MacroOptions", given);
                    return true;
                }
            case "AUTOCORRECT":
                await PutEach(Part(program, "AutoCorrect"), a, 0, "TwoInitialCapitals", "CapitalizeNamesOfDays");
                return true;
            case "PASTE.PICTURE" or "PASTE.PICTURE.LINK":
                await Do(Part(FrontSheet, "Pictures"), "Paste", name == "PASTE.PICTURE.LINK");
                return true;
            case "PROTECT.REVISIONS" or "UNPROTECT.REVISIONS":
                if (name == "PROTECT.REVISIONS")
                    await Do(new WorkbookObject(FrontBook), "ProtectSharing", VbaValue.Missing, VbaValue.Missing, VbaValue.Missing, VbaValue.Missing, VbaValue.Missing, a.Has(0) ? await a.Text(0) : VbaValue.Missing);
                else
                    await Do(new WorkbookObject(FrontBook), "UnprotectSharing", a.Has(0) ? await a.Text(0) : VbaValue.Missing);
                return true;
            case "STANDARD.FONT":
                await FontAsync(NormalFont(), a, 0, false);
                return true;
            case "PIVOT.TABLE.CHART":
                await Do(Part(program, "Charts"), "Add");
                return true;
            case "OPTIONS.SAVE" or "WORKGROUP" or "TRAVERSE.NOTES" or "OPTIONS.SPELL" or "SHOW.INFO" or "SHORT.MENUS" or "ENABLE.TIPWIZARD" or "SET.UPDATE.STATUS" or "TAB.ORDER" or "CONSTRAIN.NUMERIC" or "PICKLIST":
                // Belongs to windows and helpers of the program, which nothing here has.
                return true;
            default:
                return null;
        }
    }

    Worksheet[] Shown() => [.. FrontBook.Sheets.Where(s => s.Visibility == SheetVisibility.Visible)];

    /// <summary>LINKS, GET.LINK.INFO, VIEW.GET and OPTIONS.LISTS.GET: what there is to know of links, views and lists.</summary>
    async ValueTask<VbaValue> ProgramFactAsync(string name, Arguments a)
    {
        var na = VbaValue.Error(2042);
        switch (name)
        {
            case "LINKS":
                {
                    // document_text, type_num
                    var book = a.Has(0) ? Book(await a.Text(0)) : FrontBook;
                    return new WorkbookObject(book).Call("LinkSources", await a.Whole(1, 1)).AsArray is { Length: > 0 } sources
                        ? Across([.. Enumerable.Range(0, sources.Length).Select(sources.ElementAt).OrderBy(s => s.ToText(), StringComparer.OrdinalIgnoreCase)]) : na;
                }
            case "GET.LINK.INFO":
                // link_text, type_num (1 whether it is updated by itself), type_of_link, reference
                // Of links to workbooks it tells nothing (measured); of others whether they are updated by themselves.
                return await a.Whole(1, 1) == 1 && await a.Whole(2, 1) != 1 && new WorkbookObject(FrontBook).Call("LinkInfo", await a.Text(0), 1, await a.Whole(2, 1)) is { IsError: false, IsEmpty: false } way ? way.ToInt32() : na;
            case "VIEW.GET":
                {
                    var views = Part(new WorkbookObject(FrontBook), "CustomViews");
                    if (await a.Whole(0, 1) == 1)
                        return views.Call("Count").ToInt32() is > 0 and var count ? Across([.. Enumerable.Range(1, count).Select(i => Part(views, "Item", i).Call("Name"))]) : na;
                    return Part(views, "Item", await a.Text(1)).Call(await a.Whole(0) == 2 ? "PrintSettings" : "RowColSettings");
                }
            default:
                {
                    // A number gives the entries of a list, entries give the number of theirs.
                    var asked = await a.At(0);
                    if (Plain(asked).IsNumber && asked.AsObject is not RangeObject { Area.IsSingleCell: false })
                        return excel.Object.Call("GetCustomListContents", Plain(asked).ToInt32()).AsArray is { } entries ? Across([.. Enumerable.Range(0, entries.Length).Select(entries.ElementAt)]) : false;
                    return excel.Object.Call("GetCustomListNum", asked) is var number && number.ToInt32() > 0 ? VbaValue.Double(number.ToInt32()) : false;
                }
        }
    }

    /// <summary>
    /// A command with "?" behind its name shows Excel's dialog for it, with its arguments in it: the host does (<see cref="IExcelHost.ShowDialog"/>). One that has no dialog does what the command
    /// does without the sign.
    /// </summary>
    async ValueTask<VbaValue> AskedAsync(string name, Arguments a)
    {
        var plain = name[..^1];
        if (plain is "ALERT" or "INPUT" || !ExcelLibrary.Library.FindConstant("xlDialog" + plain.Replace(".", "", StringComparison.Ordinal), out var number))
            return await CommandAsync(plain, a) ?? VbaValue.Error(2029);
        var given = new VbaValue[Math.Min(a.Count, 30)];
        for (var i = 0; i < given.Length; i++)
            given[i] = a.Has(i) ? await a.Value(i) : VbaValue.Missing;
        return await Do(Part(Part(excel.Object, "Dialogs"), "Item", number), "Show", given);
    }
}
