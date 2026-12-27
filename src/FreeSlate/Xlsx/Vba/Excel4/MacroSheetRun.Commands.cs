using FreeSlate.Vba;
using FreeSlate.Xlsx.Formulas;
using static FreeSlate.Xlsx.Vba.MemberCalls;

namespace FreeSlate.Xlsx.Vba;

// The commands of macro sheets: each does what the member of the objects does that took its place. What reaches beyond the workbook goes through the host, which refuses it where it says nothing else.
sealed partial class MacroSheetRun
{
    /// <summary>Gives properties of an object the values of arguments that were given.</summary>
    static async ValueTask PutEach(VbaObject target, Arguments a, int first, params string[] members)
    {
        for (var i = 0; i < members.Length; i++)
        {
            if (members[i].Length > 0 && a.Has(first + i))
                await Put(target, members[i], await a.Value(first + i));
        }
    }

    Worksheet Front => excel.ActiveSheet ?? throw ExcelErrors.Failed("No sheet is there.");

    Workbook FrontBook => excel.ActiveWorkbook ?? throw ExcelErrors.Failed("No workbook is open.");

    VbaObject Window => new WindowObject(FrontBook);

    /// <summary>The number of a color as Excel 4 counts: 0 for the automatic one, 1 to 56 for the palette.</summary>
    static VbaValue Color(int index) => index is >= 1 and <= 56 ? index : -4105;

    /// <summary>Does a command; null for a name that is none of those here.</summary>
    async ValueTask<VbaValue?> CommandAsync(string name, Arguments a)
    {
        if (excel.IsCalculatingMacro && commands.Contains(name))
            throw ExcelErrors.Failed("A function a formula calls changes nothing.");
        if (await ChartCommandAsync(name, a) is { } charted)
            return charted;
        if (name.StartsWith("PIVOT.", StringComparison.Ordinal))
            return await PivotCommandAsync(name, a);
        if (await MenuCommandAsync(name, a) is { } listed)
            return listed;
        if (await DialogCommandAsync(name, a) is { } asked)
            return asked;
        if (await ObjectCommandAsync(name, a) is { } drawn)
            return drawn;
        if (await SheetCommandAsync(name, a) is { } done)
            return done;
        if (await ProgramCommandAsync(name, a) is { } set)
            return set;
        switch (name)
        {
            // ---- Messages
            case "ALERT":
                {
                    var answer = await excel.Host.ShowMessage(new VbaMessage(await a.Text(0), await a.Whole(1, 2) switch { 1 => 1 + 32, 3 => 16, _ => 64 }, "Microsoft Excel"));
                    return answer == VbaMessageButton.Ok;
                }
            case "MESSAGE":
                excel.StatusBar = await a.Flag(0) ? await a.Text(1) : null;
                return true;
            case "BEEP":
                excel.Host.Beep();
                return true;
            case "INPUT":
                return await InputAsync(a);
            case "ECHO":
                excel.ScreenUpdating = a.Has(0) ? await a.Flag(0) : !excel.ScreenUpdating;
                return true;

            // ---- Selecting
            case "SELECT":
                {
                    if (!a.Has(0) && !a.Has(1))
                        return true;
                    var what = await a.At(0);
                    if (what.IsText && CellsIn(what.ToText()) == null)
                    {
                        // Names of objects of the sheet, with commas between them; the second argument says whether they take the place of what was selected.
                        var replaces = !a.Has(1) || await a.Flag(1);
                        foreach (var one in Objects(what.ToText()).ToList())
                        {
                            await Do(OldObject.Of(one), "Select", replaces);
                            replaces = false;
                        }
                        return true;
                    }
                    var cells = what.IsMissing ? Selection() : Cells(what);
                    if (cells.Sheet != Front)
                        throw ExcelErrors.Failed("The cells are on another sheet.");
                    var active = a.Has(1) ? (await a.Cells(1)).Area.First : cells.Area.First;
                    await excel.SelectAsync(cells.Sheet, cells.Areas, active);
                    return true;
                }
            case "SELECT.END":
                await Do(First(ActiveCell()).Call("End", await a.Whole(0, 1) switch { 1 => -4159, 2 => -4161, 3 => -4162, _ => -4121 }).AsObject!, "Select");
                return true;
            case "SELECT.LAST.CELL":
                await Do(ActiveCell().Call("SpecialCells", 11).AsObject!, "Select");
                return true;
            case "SELECT.SPECIAL":
                {
                    var kind = await a.Whole(0) switch { 1 => -4144, 2 => 2, 3 => -4123, 4 => 4, 5 => 5, 6 => 6, 10 => 8, 11 => 11, 12 => 12, _ => throw ExcelErrors.NotDone("SELECT.SPECIAL of this kind") };
                    await Do((kind == 5 ? ActiveCell().Call("CurrentRegion") : kind == 6 ? ActiveCell().Call("CurrentArray") : a.Has(1) && kind is 2 or -4123 ? Selection().Call("SpecialCells", kind, await a.Whole(1)) : Selection().Call("SpecialCells", kind)).AsObject!, "Select");
                    return true;
                }
            case "FORMULA.GOTO":
                await excel.GotoAsync(await a.Cells(0), await a.Flag(1));
                return true;
            case "SHOW.ACTIVE.CELL" or "SHOW.CLIPBOARD" or "UNDO" or "REPEAT" or "SPLIT" or "A1.R1C1":
                if (name == "A1.R1C1")
                    excel.ReferenceStyle = await a.Flag(0, true) ? ReferenceStyle.A1 : ReferenceStyle.R1C1;
                else if (name is "UNDO" or "REPEAT")
                    throw ExcelErrors.NotDone($"{name} in a macro");
                return true;

            // ---- Entering
            case "FORMULA" or "FORMULA.FILL" or "FORMULA.ARRAY":
                {
                    var cells = a.Has(1) ? await a.Cells(1) : name == "FORMULA" ? ActiveCell() : Selection();
                    var value = await a.Value(0);
                    if (name == "FORMULA")
                        cells = First(cells);
                    if (!value.IsText)
                        await Put(cells, "Value", value);
                    else if (name == "FORMULA.ARRAY")
                        await Put(cells, "FormulaArray", value);
                    else
                    {
                        // The text is in the user's language, and no other is understood (measured with a German Excel: "=R[-1]C+1" is #VALUE! there).
                        await Put(cells, "FormulaR1C1Local", value);
                    }
                    return true;
                }
            case "FORMULA.CONVERT":
                {
                    var (from, to) = (await a.Flag(1) ? ReferenceStyle.A1 : ReferenceStyle.R1C1, await a.Flag(2) ? ReferenceStyle.A1 : ReferenceStyle.R1C1);
                    var english = Front.AsTyped((await a.Text(0)).TrimStart('='), 0, 0, from);
                    return Front.FormulaToLocal(english, default, null, to);
                }
            case "FORMULA.REPLACE":
                await Do(a.Has(5) && await a.Flag(5) ? ActiveCell() : Selection(), "Replace", await a.Text(0), await a.Text(1), await a.Whole(2, 2), await a.Whole(3, 1), await a.Flag(4), await a.Flag(6));
                return true;
            case "FORMULA.FIND":
                {
                    if ((await Do(Part(excel.ObjectOf(Front), "Cells"), "Find", await a.Text(0), ActiveCell(), await a.Whole(1, 1) switch { 1 => -4123, 2 => -4163, _ => -4144 }, await a.Whole(2, 2), await a.Whole(3, 1), await a.Whole(4, 1), await a.Flag(5))).AsObject is not { } found)
                        return false;
                    await Do(found, "Select");
                    return true;
                }
            case "CLEAR":
                await Do(Selection(), await a.Whole(0, 3) switch { 1 => "Clear", 2 => "ClearFormats", 4 => "ClearNotes", _ => "ClearContents" });
                return true;
            case "FILL.DOWN" or "FILL.RIGHT" or "FILL.UP" or "FILL.LEFT":
                await Do(Selection(), name switch { "FILL.DOWN" => "FillDown", "FILL.RIGHT" => "FillRight", "FILL.UP" => "FillUp", _ => "FillLeft" });
                return true;
            case "INSERT":
                await Shifted("Insert", await a.Whole(0, 2) switch { 1 => -4161, 3 => 1, 4 => 2, _ => -4121 });
                return true;
            case "EDIT.DELETE":
                await Shifted("Delete", await a.Whole(0, 2) switch { 1 => -4159, 3 => 1, 4 => 2, _ => -4162 });
                return true;
            case "NOTE":
                {
                    var cell = First(a.Has(1) ? await a.Cells(1) : ActiveCell());
                    if (!a.Has(0))
                        cell.Call("ClearNotes");
                    else
                        cell.Call("NoteText", await a.Text(0));
                    return true;
                }
            case "DATA.SERIES":
                await Do(Selection(), "DataSeries", await a.Whole(0, 2), await a.Whole(1, 1) switch { 2 => 2, 3 => 3, 4 => 4, _ => -4132 }, await a.Whole(2, 1), await a.Number(3, 1), a.Has(4) ? await a.Value(4) : VbaValue.Missing, await a.Flag(5));
                return true;
            case "SORT":
                {
                    var given = new List<VbaValue>();
                    for (var i = 0; i < 3; i++)
                    {
                        var key = a.Has(1 + 2 * i) ? await a.Cells(1 + 2 * i) : (VbaValue?)null;
                        var order = await a.Whole(2 + 2 * i, 1);
                        given.AddRange(i switch { 0 => [key ?? VbaValue.Missing, order], 1 => [key ?? VbaValue.Missing, VbaValue.Missing, order], _ => [key ?? VbaValue.Missing, order] });
                    }
                    given.AddRange([await a.Whole(7, 2), await a.Whole(8, 1), await a.Flag(9), await a.Whole(0, 1)]);
                    await Do(Selection(), "Sort", [.. given]);
                    return true;
                }
            case "GOAL.SEEK":
                return (await Do(First(await a.Cells(0)), "GoalSeek", await a.Value(1), await a.Cells(2))).ToBoolean();
            case "TABLE":
                await Do(Selection(), "Table", a.Has(0) ? await a.Cells(0) : VbaValue.Missing, a.Has(1) ? await a.Cells(1) : VbaValue.Missing);
                return true;

            // ---- The clipboard
            case "COPY" or "CUT":
                await Do(a.Has(0) ? await a.Cells(0) : Selection(), name == "COPY" ? "Copy" : "Cut", a.Has(1) ? await a.Cells(1) : VbaValue.Missing);
                return true;
            case "PASTE":
                await Do(excel.ObjectOf(Front), "Paste", a.Has(0) ? await a.Cells(0) : VbaValue.Missing);
                return true;
            case "PASTE.SPECIAL":
                await Do(Selection(), "PasteSpecial", await a.Whole(0, 1) switch { 2 => -4123, 3 => -4163, 4 => -4122, 5 => -4144, 6 => 7, _ => -4104 }, await a.Whole(1, 1) switch { 2 => 2, 3 => 3, 4 => 4, 5 => 5, _ => -4142 }, await a.Flag(2), await a.Flag(3));
                return true;
            case "CANCEL.COPY":
                excel.Object.Let("CutCopyMode", false);
                return true;

            // ---- Looks
            case "FORMAT.NUMBER":
                await Put(Selection(), "NumberFormatLocal", await a.Text(0));
                return true;
            case "FORMAT.FONT" or "FONT.PROPERTIES":
                {
                    // For an object: its name and which of its letters stand behind the rest.
                    var letters = name == "FORMAT.FONT" && a.Has(9) ? OldObject.Of(Objects(await a.Text(9)).First()) : Target();
                    if (name == "FORMAT.FONT" && (a.Has(10) || a.Has(11)))
                        letters = Part(letters, "Characters", await a.Whole(10, 1), a.Has(11) ? await a.Whole(11) : VbaValue.Missing);
                    await FontAsync(Part(letters, "Font"), a, 0, name == "FONT.PROPERTIES");
                    return true;
                }
            case "ALIGNMENT":
                await AlignAsync(Target(), a, 0);
                return true;
            case "BORDER":
                await BorderAsync(a);
                return true;
            case "PATTERNS":
                await PatternAsync(Part(Selection(), "Interior"), a, 0);
                return true;
            case "APPLY.STYLE":
                await Put(Selection(), "Style", await a.Text(0));
                return true;
            case "COLUMN.WIDTH" or "ROW.HEIGHT":
                {
                    // num, reference, standard, type_num: 1 hides, 2 shows, 3 fits
                    var cells = a.Has(1) ? await a.Cells(1) : Selection();
                    var lines = Part(cells, name == "COLUMN.WIDTH" ? "EntireColumn" : "EntireRow");
                    if (await a.Whole(3) is >= 1 and <= 3 and var way)
                    {
                        if (way == 3)
                            await Do(lines, "AutoFit");
                        else
                            await Put(lines, "Hidden", way == 1);
                    }
                    else if (await a.Flag(2))
                        await Put(lines, name == "COLUMN.WIDTH" ? "UseStandardWidth" : "UseStandardHeight", true);
                    else
                        await Put(lines, name == "COLUMN.WIDTH" ? "ColumnWidth" : "RowHeight", await a.Number(0));
                    return true;
                }
            case "CELL.PROTECTION":
                await PutEach(Selection(), a, 0, "Locked", "FormulaHidden");
                return true;

            // ---- Names
            case "DEFINE.NAME":
                {
                    var called = await a.Text(0);
                    var means = a.Has(1) ? await a.At(1) : Selection();
                    var text = means.IsText ? means.ToText() : TextOf(means) ?? throw ExcelErrors.Mismatch();
                    if (means.IsText && text.StartsWith('='))
                        FrontBook.Names.SetLocal(called, text, Front, Front.HasCells ? Front.ActiveCell : default, null, ReferenceStyle.R1C1);
                    else
                        FrontBook.Names.Set(called, text);
                    return true;
                }
            case "DELETE.NAME":
                if (!FrontBook.Names.Remove(await a.Text(0)) && !FrontBook.Names.Remove(await a.Text(0), Front))
                    throw ExcelErrors.Failed("There is no such name.");
                return true;
            case "CREATE.NAMES":
                await Do(Selection(), "CreateNames", await a.Flag(0), await a.Flag(1), await a.Flag(2), await a.Flag(3));
                return true;

            // ---- Sheets
            case "WORKBOOK.ACTIVATE" or "WORKBOOK.SELECT":
                {
                    var wanted = a.Has(0) ? await a.At(0) : (VbaValue)Front.Name;
                    if (wanted.AsArray is { } many)
                        await excel.SelectAsync([.. Enumerable.Range(0, many.Length).Select(i => Sheet(many.ElementAt(i).ToText()))]);
                    else
                        await excel.ActivateAsync(Sheet(Plain(wanted).ToText()));
                    return true;
                }
            case "WORKBOOK.NEXT" or "WORKBOOK.PREV":
                {
                    var shown = FrontBook.Sheets.Where(s => s.Visibility == SheetVisibility.Visible).ToList();
                    var at = shown.IndexOf(Front) + (name == "WORKBOOK.NEXT" ? 1 : -1);
                    if (at >= 0 && at < shown.Count)
                        await excel.ActivateAsync(shown[at]);
                    return true;
                }
            case "WORKBOOK.INSERT":
                await excel.InsertSheetAsync(FrontBook, await a.Whole(0, 1) switch { 1 => SheetKind.Worksheet, 2 => SheetKind.Chart, 3 or 4 => SheetKind.Macro, 5 => SheetKind.Dialog, _ => throw ExcelErrors.NotDone("WORKBOOK.INSERT of this kind") });
                return true;
            case "WORKBOOK.DELETE":
                await Do(excel.ObjectOf(a.Has(0) ? Sheet(await a.Text(0)) : Front), "Delete");
                return true;
            case "WORKBOOK.NAME":
                excel.ObjectOf(Sheet(await a.Text(0))).Let("Name", await a.Text(1));
                return true;
            case "WORKBOOK.HIDE" or "WORKBOOK.UNHIDE":
                excel.ObjectOf(a.Has(0) ? Sheet(await a.Text(0)) : Front).Let("Visible", name == "WORKBOOK.UNHIDE" ? -1 : await a.Flag(1) ? 2 : 0);
                return true;
            case "WORKBOOK.COPY" or "WORKBOOK.MOVE":
                {
                    var sheet = excel.ObjectOf(a.Has(0) ? Sheet(await a.Text(0)) : Front);
                    var place = await a.Whole(2, 1);
                    var book = a.Has(1) ? Book(await a.Text(1)) : FrontBook;
                    var beside = excel.ObjectOf(book.Sheets[Math.Clamp(place, 1, book.Sheets.Count) - 1]);
                    await Do(sheet, name == "WORKBOOK.COPY" ? "Copy" : "Move", place > book.Sheets.Count ? [VbaValue.Missing, beside] : [beside]);
                    return true;
                }
            case "WORKBOOK.PROTECT" or "PROTECT.DOCUMENT":
                return await ProtectAsync(name, a);

            // ---- Workbooks and windows
            case "NEW":
                {
                    // type_num: 1 worksheet, 2 chart of the selected cells, 3 macro sheet, 4 one that speaks English everywhere, 5 workbook; add_logical puts it into the workbook in front
                    var kind = await a.Whole(0, 5);
                    if (kind == 2)
                        await Do(Part(excel.Object, "Charts"), "Add");
                    else if (await a.Flag(2))
                        await Do(Part(new WorkbookObject(FrontBook), "Sheets"), "Add", VbaValue.Missing, VbaValue.Missing, VbaValue.Missing, kind switch { 3 => 3, 4 => 4, _ => -4167 });
                    else if (kind is 3 or 4)
                        await Do(Part(excel.Object, "Workbooks"), "Add", kind);
                    else
                        await excel.AddAsync();
                }
                return true;
            case "OPEN":
                await excel.OpenAsync(excel.WholePath(await a.Text(0)), a.Has(4) ? await a.Text(4) : null);
                return true;
            case "SAVE":
                return await excel.SaveAsync(FrontBook);
            case "SAVE.AS":
                {
                    var kind = a.Has(1) ? await a.Whole(1) : (int?)null;
                    if (kind is null)
                        await excel.SaveAsAsync(FrontBook, excel.WholePath(await a.Text(0)), a.Has(2) ? await a.Text(2) : null);
                    else
                        await excel.SaveWithAsync(FrontBook, excel.WholePath(await a.Text(0)), kind switch { 1 => 56, 2 => 2, 3 => -4158, 6 => 6, 9 => 9, 51 => 51, 52 => 52, 50 => 50, 56 => 56, _ => throw ExcelErrors.NotDone($"SAVE.AS in the format {kind}") }, a.Has(2) ? await a.Text(2) : null);
                    return true;
                }
            case "SAVE.WORKSPACE" or "SAVE.NEW.OBJECT":
                throw ExcelErrors.NotDone($"{name} of macro sheets");
            case "FILE.CLOSE" or "CLOSE":
                // One closes the workbook, the other its window, and the workbook with the last one.
                if (name == "CLOSE" && FrontBook.Windows.Count > 1)
                {
                    await Do(Window, "Close");
                    return true;
                }
                return await excel.CloseAsync(FrontBook, a.Has(0) ? await a.Flag(0) : null);
            case "CLOSE.ALL":
                foreach (var book in excel.Workbooks.Where(b => b != Now.Sheet.Workbook).ToArray())
                    await excel.CloseAsync(book);
                return true;
            case "ACTIVATE":
                {
                    var wanted = await a.Text(0);
                    if (wanted.StartsWith('['))
                        await excel.ActivateAsync(Sheet(wanted));
                    else
                        await excel.ActivateAsync(Book(wanted));
                    return true;
                }
            case "ACTIVATE.NEXT" or "ACTIVATE.PREV":
                {
                    var books = excel.Workbooks;
                    var at = Enumerable.Range(0, books.Count).First(i => books[i] == FrontBook);
                    await excel.ActivateAsync(books[(at + (name == "ACTIVATE.NEXT" ? 1 : books.Count - 1)) % books.Count]);
                    return true;
                }
            case "WINDOW.MAXIMIZE" or "WINDOW.MINIMIZE" or "WINDOW.RESTORE":
                await Put(Window, "WindowState", name switch { "WINDOW.MAXIMIZE" => -4137, "WINDOW.MINIMIZE" => -4140, _ => -4143 });
                return true;
            case "HIDE" or "WINDOW.SIZE" or "WINDOW.MOVE":
                if (name == "HIDE")
                    await Put(Window, "Visible", false);
                else if (name == "WINDOW.SIZE")
                    await PutEach(Window, a, 0, "Width", "Height");
                else
                    await PutEach(Window, a, 0, "Left", "Top");
                return true;
            case "DISPLAY":
                // formulas, gridlines, headings, zeros, color_num, reserved, outline
                await PutEach(Window, a, 0, "DisplayFormulas", "DisplayGridlines", "DisplayHeadings", "DisplayZeros", "", "", "DisplayOutline");
                return true;
            case "ZOOM":
                await Put(Window, "Zoom", a.Has(0) ? await a.Value(0) : 100);
                return true;
            case "FREEZE.PANES":
                await Put(Window, "FreezePanes", a.Has(0) ? await a.Flag(0) : !Window.Call("FreezePanes").ToBoolean());
                return true;
            case "HSCROLL" or "VSCROLL":
                await Put(Window, name == "HSCROLL" ? "ScrollColumn" : "ScrollRow", Math.Max(1, await a.Whole(0, 1)));
                return true;
            case "HLINE" or "VLINE" or "HPAGE" or "VPAGE":
                {
                    var by = await a.Whole(0, 1);
                    await Do(Window, name[1] == 'L' ? "SmallScroll" : "LargeScroll", name[0] == 'V' ? [by] : [VbaValue.Missing, VbaValue.Missing, by]);
                    return true;
                }

            // ---- Calculating and settings
            case "CALCULATE.NOW" or "CALCULATE.DOCUMENT":
                await excel.CalculateAsync();
                return true;
            case "CALCULATION":
                // type_num, iter, max_num, max_change
                if (a.Has(0))
                    await Put(excel.Object, "Calculation", await a.Whole(0) switch { 2 => 2, 3 => -4135, _ => -4105 });
                await PutEach(excel.Object, a, 1, "Iteration", "MaxIterations", "MaxChange");
                return true;
            case "PRECISION":
                FrontBook.PrecisionAsDisplayed = !await a.Flag(0, FrontBook.PrecisionAsDisplayed);
                return true;
            case "WORKSPACE":
                return true;

            // ---- Beyond the workbook: the host decides
            case "EXEC":
                return VbaValue.Double(await excel.Host.Shell(await a.Text(0), await a.Whole(1, 2)));
            case "SEND.KEYS":
                await excel.Host.SendKeys(await a.Text(0), await a.Flag(1));
                return true;
            case "APP.ACTIVATE":
                await excel.Host.Activate(await a.Text(0), await a.Flag(1));
                return true;
            case "DIRECTORY":
                return excel.WholePath(a.Has(0) ? await a.Text(0) : ".").TrimEnd('\\', '.');
            case "FILES":
                return excel.FilesLike(await a.Text(0, "*.*")) is { Length: > 0 } list ? Across([.. list.Select(f => (VbaValue)f)]) : VbaValue.Error(2042);
            case "FILE.EXISTS":
                return excel.HasFile(excel.WholePath(await a.Text(0)));
            case "FILE.DELETE":
                excel.DeleteFile(excel.WholePath(await a.Text(0)));
                return true;
            case "QUIT":
                excel.Object.Call("Quit");
                IsHalted = true;
                return true;
            case "CALL" or "REGISTER" or "REGISTER.ID" or "UNREGISTER" or "INITIATE" or "EXECUTE" or "POKE" or "REQUEST" or "TERMINATE" or "FOPEN" or "FCLOSE" or "FREAD" or "FREADLN" or "FWRITE" or "FWRITELN" or "FPOS" or "FSIZE"
                or "SEND.MAIL" or "OPEN.MAIL" or "PRINT" or "SOUND.PLAY":
                throw new VbaException(70, $"Permission denied: {name} reaches beyond the workbook, and nothing here does it.");
            default:
                return null;
        }
    }

    /// <summary>The commands a function macro a formula calls may use all the same: they change nothing.</summary>
    static readonly HashSet<string> harmless = new(StringComparer.Ordinal) { "FORMULA.CONVERT", "DIRECTORY", "FILES", "FILE.EXISTS", "ECHO" };

    /// <summary>The commands that change the workbook or show something.</summary>
    static readonly HashSet<string> commands = new(("ALERT MESSAGE BEEP INPUT SELECT SELECT.END SELECT.LAST.CELL SELECT.SPECIAL FORMULA.GOTO A1.R1C1 FORMULA FORMULA.FILL FORMULA.ARRAY FORMULA.REPLACE FORMULA.FIND CLEAR FILL.DOWN FILL.RIGHT FILL.UP "
        + "FILL.LEFT INSERT EDIT.DELETE NOTE DATA.SERIES SORT GOAL.SEEK TABLE COPY CUT PASTE PASTE.SPECIAL CANCEL.COPY FORMAT.NUMBER FORMAT.FONT FONT.PROPERTIES ALIGNMENT BORDER PATTERNS APPLY.STYLE COLUMN.WIDTH ROW.HEIGHT CELL.PROTECTION "
        + "DEFINE.NAME DELETE.NAME CREATE.NAMES WORKBOOK.ACTIVATE WORKBOOK.SELECT WORKBOOK.NEXT WORKBOOK.PREV WORKBOOK.INSERT WORKBOOK.DELETE WORKBOOK.NAME WORKBOOK.HIDE WORKBOOK.UNHIDE WORKBOOK.COPY WORKBOOK.MOVE WORKBOOK.PROTECT "
        + "PROTECT.DOCUMENT NEW OPEN SAVE SAVE.AS FILE.CLOSE CLOSE CLOSE.ALL ACTIVATE ACTIVATE.NEXT ACTIVATE.PREV WINDOW.MAXIMIZE WINDOW.MINIMIZE WINDOW.RESTORE HIDE WINDOW.SIZE WINDOW.MOVE DISPLAY ZOOM FREEZE.PANES HSCROLL VSCROLL "
        + "CALCULATE.NOW CALCULATE.DOCUMENT CALCULATION PRECISION EXEC SEND.KEYS APP.ACTIVATE FILE.DELETE QUIT "
        + "GALLERY.AREA GALLERY.BAR GALLERY.COLUMN GALLERY.LINE GALLERY.PIE GALLERY.RADAR GALLERY.SCATTER GALLERY.DOUGHNUT GALLERY.3D.AREA GALLERY.3D.BAR GALLERY.3D.COLUMN GALLERY.3D.LINE GALLERY.3D.PIE GALLERY.3D.SURFACE GALLERY.CUSTOM "
        + "COMBINATION CHART.WIZARD PREFERRED SET.PREFERRED ADD.CHART.AUTOFORMAT DELETE.CHART.AUTOFORMAT ADD.OVERLAY DELETE.OVERLAY FORMAT.MAIN FORMAT.OVERLAY FORMAT.CHART FORMAT.CHARTTYPE MAIN.CHART.TYPE MAIN.CHART OVERLAY LEGEND "
        + "FORMAT.LEGEND AXES GRIDLINES ATTACH.TEXT VIEW.3D OPTIONS.CHART EDIT.SERIES ERRORBAR.X ERRORBAR.Y SCALE SELECT.CHART SELECT.PLOT.AREA COPY.CHART ADD.ARROW DATA.LABEL CHART.TREND SERIES.AXES SERIES.ORDER SERIES.X SERIES.Y "
        + "INSERT.TITLE FORMAT.TEXT CHART.ADD.DATA INSERTDATATABLE FORMAT.MOVE FORMAT.SIZE DELETE.FORMAT " + PivotCommands + " " + MenuCommands + " " + DialogCommands + " " + ObjectCommands + " " + SheetCommands + " " + ProgramCommands).Split(' '), StringComparer.Ordinal);

    /// <summary>Whether macro sheets know a name as one of their functions or commands.</summary>
    public static bool Knows(string name) => commands.Contains(name.TrimEnd('?')) || harmless.Contains(name);

    async ValueTask Shifted(string member, int way)
    {
        var cells = Selection();
        await (way is 1 or 2 ? Do(Part(cells, way == 1 ? "EntireRow" : "EntireColumn"), member) : Do(cells, member, way));
    }

    /// <summary>BORDER(outline, left, right, top, bottom, shade, outline_color, left_color, right_color, top_color, bottom_color).</summary>
    /// <summary>A line of cells by the numbers of BORDER.</summary>
    static (int Style, int Weight) Line(int number) => number switch { 2 => (1, -4138), 3 => (-4115, 2), 4 => (-4118, 2), 5 => (1, 4), 6 => (-4119, 4), 7 => (1, 1), _ => (1, 2) };

    /// <summary>What FORMAT.FONT takes from an argument on: name, size, bold, italic, underlined, struck through, color; or what FONT.PROPERTIES does.</summary>
    static async ValueTask FontAsync(VbaObject font, Arguments a, int first, bool isLong)
    {
        if (isLong)
        {
            // font, font_style, size, strikethrough, superscript, subscript, outline, shadow, underline, color
            await PutEach(font, a, first, "Name", "FontStyle", "Size", "Strikethrough", "Superscript", "Subscript");
            if (a.Has(first + 8))
                await Put(font, "Underline", await a.Whole(first + 8) switch { 2 => 2, 3 => -4119, 4 => 4, 5 => 5, _ => -4142 });
            if (a.Has(first + 9))
                await Put(font, "ColorIndex", Color(await a.Whole(first + 9)));
            return;
        }
        await PutEach(font, a, first, "Name", "Size", "Bold", "Italic", "", "Strikethrough");
        if (a.Has(first + 4))
            await Put(font, "Underline", await a.Flag(first + 4) ? 2 : -4142);
        if (a.Has(first + 6))
            await Put(font, "ColorIndex", Color(await a.Whole(first + 6)));
    }

    /// <summary>What ALIGNMENT takes from an argument on: across, wrapped, down, turned.</summary>
    static async ValueTask AlignAsync(VbaObject target, Arguments a, int first)
    {
        if (a.Has(first))
            await Put(target, "HorizontalAlignment", await a.Whole(first) switch { 2 => -4131, 3 => -4108, 4 => -4152, 5 => 5, 6 => -4130, 7 => 7, 8 => -4117, _ => 1 });
        if (a.Has(first + 1) && target is not IDrawn)
            await Put(target, "WrapText", await a.Flag(first + 1));
        if (a.Has(first + 2))
            await Put(target, "VerticalAlignment", await a.Whole(first + 2) switch { 1 => -4160, 2 => -4108, 4 => -4130, 5 => -4117, _ => -4107 });
        if (a.Has(first + 3))
            await Put(target, "Orientation", await a.Whole(first + 3) switch { 1 => -4166, 2 => -4171, 3 => -4170, _ => -4128 });
    }

    /// <summary>What PATTERNS takes for cells from an argument on: the pattern, its color, that of the ground. A plain area has the first color.</summary>
    static async ValueTask PatternAsync(VbaObject interior, Arguments a, int first)
    {
        var pattern = await a.Whole(first, 1);
        if (pattern == 0)
        {
            await Put(interior, "Pattern", -4142);
            return;
        }
        await Put(interior, "Pattern", PatternOf(pattern));
        if (a.Has(first + 1))
            await Put(interior, pattern == 1 ? "ColorIndex" : "PatternColorIndex", Color(await a.Whole(first + 1)));
        if (a.Has(first + 2) && pattern != 1)
            await Put(interior, "ColorIndex", Color(await a.Whole(first + 2)));
    }

    async ValueTask BorderAsync(Arguments a)
    {
        var cells = Selection();
        if (a.Has(0) && await a.Whole(0) is > 0 and var around)
            await Do(cells, "BorderAround", Line(around).Style, Line(around).Weight, a.Has(6) ? Color(await a.Whole(6)) : -4105);
        int[][] sides = [[7, 11], [10, 11], [8, 12], [9, 12]];
        for (var i = 0; i < sides.Length; i++)
        {
            if (!a.Has(1 + i))
                continue;
            var number = await a.Whole(1 + i);
            foreach (var side in sides[i])
            {
                // Every cell has the line, not the first or the last alone.
                if (side == 11 && cells.Area.Columns == 1 || side == 12 && cells.Area.Rows == 1)
                    continue;
                var border = Part(cells, "Borders", side);
                await Put(border, "LineStyle", number == 0 ? -4142 : Line(number).Style);
                if (number == 0)
                    continue;
                await Put(border, "Weight", Line(number).Weight);
                if (a.Has(7 + i))
                    await Put(border, "ColorIndex", Color(await a.Whole(7 + i)));
            }
        }
        if (await a.Flag(5))
            await Put(Part(cells, "Interior"), "Pattern", 17);
    }

    /// <summary>PROTECT.DOCUMENT(contents, windows, password, objects, scenarios) and WORKBOOK.PROTECT(structure, windows, password).</summary>
    async ValueTask<VbaValue> ProtectAsync(string name, Arguments a)
    {
        var password = a.Has(2) ? (VbaValue)await a.Text(2) : VbaValue.Missing;
        var target = name == "PROTECT.DOCUMENT" ? excel.ObjectOf(Front) : new WorkbookObject(FrontBook);
        if (!await a.Flag(0, true))
            await Do(target, "Unprotect", password);
        else if (name == "PROTECT.DOCUMENT")
            await Do(target, "Protect", password, await a.Flag(3, true), true, await a.Flag(4, true));
        else
            await Do(target, "Protect", password, true, await a.Flag(1));
        return true;
    }

    /// <summary>INPUT(message, type, title, default, x, y): what the user typed, as a value of the type wanted; FALSE where he cancels. Application.InputBox has the same types.</summary>
    async ValueTask<VbaValue> InputAsync(Arguments a) =>
        await Do(excel.Object, "InputBox", await a.Text(0), a.Has(2) ? await a.Value(2) : VbaValue.Missing, a.Has(3) ? await a.At(3) : VbaValue.Missing, VbaValue.Missing, VbaValue.Missing, VbaValue.Missing, VbaValue.Missing, await a.Whole(1, 7));
}
