using System.Globalization;
using FreeSlate.Vba;
using FreeSlate.Xlsx.Formulas;
using FreeSlate.Xlsx.Shapes;
using static FreeSlate.Xlsx.Vba.MemberCalls;

namespace FreeSlate.Xlsx.Vba;

// The commands of macro sheets for what is drawn on sheets: shapes, text boxes, pictures, buttons and the other controls. They work on what is selected; names say which are meant otherwise.
sealed partial class MacroSheetRun
{
    const string ObjectCommands = "CREATE.OBJECT ASSIGN.TO.OBJECT BRING.TO.FRONT SEND.TO.BACK DUPLICATE GROUP UNGROUP HIDE.OBJECT OBJECT.PROPERTIES OBJECT.PROTECTION RENAME.OBJECT FORMAT.SHAPE EXTEND.POLYGON "
        + "TEXT.BOX INSERT.PICTURE COPY.PICTURE ENABLE.OBJECT CHECKBOX.PROPERTIES EDITBOX.PROPERTIES LABEL.PROPERTIES LISTBOX.PROPERTIES PUSHBUTTON.PROPERTIES SCROLLBAR.PROPERTIES LINK.COMBO LINK.FORMAT INSERT.OBJECT";

    /// <summary>What Excel 4 counts as the types of objects, by the names of their collections: the ninth and tenth are polygons.</summary>
    static readonly string[] objectTypes = ["", "Lines", "Rectangles", "Ovals", "Arcs", "ChartObjects", "TextBoxes", "Buttons", "Pictures", "Drawings", "Drawings", "CheckBoxes", "OptionButtons", "EditBoxes", "Labels", "",
        "Spinners", "ScrollBars", "ListBoxes", "GroupBoxes", "DropDowns"];

    /// <summary>What the objects are called: the words macros are told.</summary>
    static readonly string[] objectWords = ["", "Line", "Rectangle", "Oval", "Arc", "Chart", "Text", "Button", "Picture", "Drawing", "Drawing", "Check Box", "Option Button", "Edit Box", "Label", "", "Spinner", "Scroll Bar",
        "List Box", "Group Box", "Drop Down"];

    /// <summary>How far the handles of a quarter of an ellipse are from its ends.</summary>
    const double Bend = 0.5522847498;

    /// <summary>A place in points on whole pixels.</summary>
    static double Pixels(double points) => Math.Floor(points / 0.75 + 1e-6) * 0.75;

    /// <summary>The galleries of charts by their numbers.</summary>
    static readonly string[] galleries = ["AREA", "BAR", "COLUMN", "LINE", "PIE", "SCATTER", "COMBINATION", "3D.AREA", "3D.COLUMN", "3D.LINE", "3D.PIE", "RADAR", "3D.BAR", "3D.SURFACE", "DOUGHNUT"];

    /// <summary>The objects that are selected; null where cells or a piece of a chart are.</summary>
    VbaObject? ChosenObject => excel.SelectedObject is IDrawn { Drawings.Count: > 0 } and not ChartPiece ? excel.SelectedObject : null;

    VbaObject Chosen() => ChosenObject ?? throw ExcelErrors.Invalid();

    /// <summary>What a command for the look works on: the objects that are selected, else the cells.</summary>
    VbaObject Target() => ChosenObject ?? Selection();

    /// <summary>Objects of the sheet in front by their names, "Oval 3", with commas between them. A number alone names none, against what is written of it (measured).</summary>
    IEnumerable<SheetDrawing> Objects(string names)
    {
        foreach (var name in names.Split(',', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries))
        {
            var all = Front.Drawings;
            yield return all.FirstOrDefault(d => ShapeNames.Told(d).Equals(name, StringComparison.CurrentCultureIgnoreCase) || d.Name.Equals(name, StringComparison.CurrentCultureIgnoreCase)) ?? throw ExcelErrors.Invalid();
        }
    }

    /// <summary>The objects an argument names, else the selected ones.</summary>
    async ValueTask<List<VbaObject>> NamedObjectsAsync(Arguments a, int index) => a.Has(index) ? [.. Objects(await a.Text(index)).Select(OldObject.Of)] : [Chosen()];

    async ValueTask<VbaValue?> ObjectCommandAsync(string name, Arguments a)
    {
        switch (name)
        {
            case "CREATE.OBJECT":
                return await CreateAsync(a);
            case "ASSIGN.TO.OBJECT":
                await Put(Chosen(), "OnAction", a.Has(0) ? Called(await a.At(0)) : "");
                return true;
            case "BRING.TO.FRONT" or "SEND.TO.BACK":
                await Do(Chosen(), name == "SEND.TO.BACK" ? "SendToBack" : "BringToFront");
                return true;
            case "DUPLICATE":
                await Do((await Do(Chosen(), "Duplicate")).AsObject!, "Select");
                return true;
            case "GROUP":
                {
                    // Gives the name of the group, which is selected then.
                    var group = (await Do(Chosen(), "Group")).AsObject!;
                    await Do(group, "Select");
                    return ((IDrawn)group).Drawings[0].Name;
                }
            case "UNGROUP":
                if (Chosen() is not IDrawn { Drawings: [{ Kind: DrawingKind.Group }] })
                    throw ExcelErrors.Invalid();
                await Do((await Do(Chosen(), "Ungroup")).AsObject!, "Select");
                return true;
            case "HIDE.OBJECT":
                foreach (var one in await NamedObjectsAsync(a, 0))
                    await Put(one, "Visible", !await a.Flag(1, true));
                return true;
            case "ENABLE.OBJECT":
                foreach (var one in await NamedObjectsAsync(a, 0))
                    await Put(one, "Enabled", await a.Flag(1, true));
                return true;
            case "OBJECT.PROPERTIES":
                await PutEach(Chosen(), a, 0, "Placement", "PrintObject");
                return true;
            case "OBJECT.PROTECTION":
                await PutEach(Chosen(), a, 0, "Locked", "LockedText");
                return true;
            case "RENAME.OBJECT":
                await Put(Chosen(), "Name", await a.Text(0));
                return true;
            case "FORMAT.MOVE" when ChosenObject is { } moved:
                {
                    // x_offset, y_offset, reference: where the upper left corner goes, from a cell or from the first on.
                    var from = await CornerAsync(a, 2);
                    // What is not said stays as it is (measured).
                    if (a.Has(0))
                        await Put(moved, "Left", (from?.Call("Left").ToDouble() ?? 0) + await a.Number(0));
                    if (a.Has(1))
                        await Put(moved, "Top", (from?.Call("Top").ToDouble() ?? 0) + await a.Number(1));
                    return true;
                }
            case "FORMAT.SIZE" when ChosenObject is { } sized:
                if (a.Has(2))
                {
                    // x_off, y_off, reference: the corner across from the upper left one, which may lie before it (measured).
                    var end = (await CornerAsync(a, 2))!;
                    foreach (var (side, length, other) in new[] { ("Left", "Width", end.Call("Left").ToDouble() + await a.Number(0, 0)), ("Top", "Height", end.Call("Top").ToDouble() + await a.Number(1, 0)) })
                    {
                        var begin = sized.Call(side).ToDouble();
                        await Put(sized, side, Math.Min(begin, other));
                        await Put(sized, length, Math.Abs(other - begin));
                    }
                    return true;
                }
                await PutEach(sized, a, 0, "Width", "Height");
                return true;
            case "EDIT.DELETE" when ChosenObject != null:
                // It is for cells alone (measured).
                throw ExcelErrors.Invalid();
            case "CLEAR" when ChosenObject is { } gone:
                await Do(gone, "Delete");
                return true;
            case "PATTERNS" when ChosenObject is { } looked:
                await ObjectLookAsync(looked, a);
                return true;
            case "FORMAT.SHAPE":
                {
                    // vertex_num, insert, reference, x_offset, y_offset
                    var from = a.Has(2) ? First(await a.Cells(2)) : null;
                    var (left, top) = ((from?.Call("Left").ToDouble() ?? 0) + await a.Number(3, 0), (from?.Call("Top").ToDouble() ?? 0) + await a.Number(4, 0));
                    var shape = Chosen();
                    // A vertex that is neither put in nor moved goes.
                    if (a.Has(2) || a.Has(3) || a.Has(4))
                        await Do(shape, "Reshape", await a.Whole(0), await a.Flag(1), left - shape.Call("Left").ToDouble(), top - shape.Call("Top").ToDouble());
                    else if (await a.Flag(1))
                        throw ExcelErrors.Invalid();
                    else
                        await Do(Part(Part(shape, "ShapeRange"), "Nodes"), "Delete", await a.Whole(0));
                    return true;
                }
            case "EXTEND.POLYGON":
                {
                    // Goes on with a polygon that was made right before, and does nothing with others (measured).
                    var points = Points(await a.At(0)).ToList();
                    if (excel.StartedPolygon is { } polygon && ChosenObject is IDrawn { Drawings: [var chosen] } && chosen.Sheet == polygon.Sheet && chosen.Number == polygon.Number)
                    {
                        await ExtendAsync(chosen, points);
                        excel.StartedPolygon = chosen;
                    }
                    return true;
                }
            case "TEXT.BOX":
                {
                    // add_text, object_id_text, start_num, num_chars
                    var box = (await NamedObjectsAsync(a, 1))[0];
                    if (a.Has(2) || a.Has(3))
                        await Put(Part(box, "Characters", await a.Whole(2, 1), a.Has(3) ? await a.Whole(3) : VbaValue.Missing), "Text", await a.Text(0));
                    else
                        await Put(box, "Text", await a.Text(0));
                    // What it gives, though the text is in its place (measured).
                    return VbaValue.Error(2015);
                }
            case "INSERT.PICTURE":
                {
                    var picture = (await Do(Part(excel.ObjectOf(Front), "Pictures"), "Insert", await a.Text(0))).AsObject!;
                    await Do(picture, "Select");
                    return true;
                }
            case "COPY.PICTURE":
                // appearance: 1 as on the screen, 2 as printed; type: 1 picture, 2 bitmap
                await Do(Target(), "CopyPicture", await a.Whole(0, 1), await a.Whole(2, 1) == 2 ? 2 : -4147);
                return true;
            case "CHECKBOX.PROPERTIES":
                {
                    // value, link, accel_text, accel2_text, 3d_shading: 0 off, 1 on, 2 mixed
                    var box = Chosen();
                    if (a.Has(0))
                        await Put(box, "Value", (await a.Value(0)) is { IsNumber: false } said ? said.ToBoolean() : await a.Whole(0) switch { 0 => -4146, 1 => 1, _ => 2 });
                    await LinkAsync(box, "LinkedCell", a, 1);
                    await KeysAsync(box, a, 2);
                    await PutEach(box, a, 4, "Display3DShading");
                    return true;
                }
            case "EDITBOX.PROPERTIES":
                {
                    var box = Chosen();
                    if (a.Has(0))
                        await Put(box, "InputType", await a.Whole(0) switch { 2 => 2, 3 => -4145, 4 => 4, 5 => 5, _ => -4158 });
                    await PutEach(box, a, 1, "MultiLine", "DisplayVerticalScrollBar", "PasswordEdit");
                    return true;
                }
            case "LABEL.PROPERTIES":
                // On other sheets than dialogs a label has no keys, and nothing else is there to be set (measured).
                if (!IsInDialog && !a.Has(2))
                    throw ExcelErrors.Invalid();
                await KeysAsync(Chosen(), a, 0);
                await PutEach(Chosen(), a, 2, "Display3DShading");
                return true;
            case "LISTBOX.PROPERTIES":
                {
                    // range, link, drop_size, multi_select, 3d_shading
                    var list = Chosen();
                    await LinkAsync(list, "ListFillRange", a, 0);
                    await LinkAsync(list, "LinkedCell", a, 1);
                    await PutEach(list, a, 2, "DropDownLines", "", "Display3DShading");
                    if (a.Has(3))
                        await Put(list, "MultiSelect", await a.Whole(3) switch { 1 => -4142, 2 => -4154, 3 => 3, _ => throw ExcelErrors.Invalid() });
                    return true;
                }
            case "PUSHBUTTON.PROPERTIES":
                await PutEach(Chosen(), a, 0, "DefaultButton", "CancelButton", "DismissButton", "HelpButton");
                await KeysAsync(Chosen(), a, 4);
                return true;
            case "SCROLLBAR.PROPERTIES":
                {
                    // value, min, max, inc, page, link, 3d_shading
                    var bar = Chosen();
                    await PutEach(bar, a, 1, "Min", "Max", "SmallChange", "LargeChange", "", "Display3DShading");
                    await LinkAsync(bar, "LinkedCell", a, 5);
                    await PutEach(bar, a, 0, "Value");
                    return true;
                }
            case "LINK.COMBO":
                if (await a.Flag(0, true))
                    await Do(Chosen(), "LinkCombo");
                return true;
            case "LINK.FORMAT":
                await Put(Chosen(), "NumberFormatLinked", true);
                return true;
            case "INSERT.OBJECT":
                await Do(Part(excel.ObjectOf(Front), "OLEObjects"), "Add", a.Has(0) ? await a.Text(0) : VbaValue.Missing, a.Has(1) ? await a.Text(1) : VbaValue.Missing, await a.Flag(2), await a.Flag(3));
                return true;
            default:
                return null;
        }
    }

    /// <summary>The cell an object lies from; null where none is given. A text is none here (measured).</summary>
    async ValueTask<RangeObject?> CornerAsync(Arguments a, int index) => !a.Has(index) ? null : (await a.At(index)).AsObject is RangeObject cells ? First(cells) : throw ExcelErrors.Invalid();

    /// <summary>
    /// Links a control to cells, which an argument names as a text: A1 or a name. Of cells given themselves it is the text in them, and
    /// a text in the notation by numbers frees the control (measured).
    /// </summary>
    async ValueTask LinkAsync(VbaObject control, string member, Arguments a, int index)
    {
        if (!a.Has(index))
            return;
        var text = (await a.Text(index)).TrimStart('=');
        await Put(control, member, FormulaParser.TryParse(text, 0, 0) is { Root: RefNode { Sheet: null or { IsActive: false } } or NameNode { Sheet: null or { IsActive: false } } } parsed && (parsed.Root is not NameNode named || FormulaParser.IsName(named.Name, Letters)) ? text : "");
    }

    bool IsInDialog => Front.Kind == SheetKind.Dialog;

    /// <summary>The keys of a control, which only those of dialogs have (measured).</summary>
    async ValueTask KeysAsync(VbaObject control, Arguments a, int first)
    {
        if (IsInDialog)
            await PutEach(control, a, first, "Accelerator", "PhoneticAccelerator");
    }

    /// <summary>Goes on with a polygon by more points.</summary>
    static async ValueTask ExtendAsync(SheetDrawing polygon, List<(double X, double Y)> points)
    {
        foreach (var (x, y) in points)
            await Do(OldObject.Of(polygon), "AddVertex", x, y);
    }

    /// <summary>Points of a polygon: rows of two numbers in cells or an array.</summary>
    static IEnumerable<(double X, double Y)> Points(VbaValue given)
    {
        if (given.AsObject is RangeObject cells)
            given = cells.Call("Value2");
        if (given.AsArray is not { Rank: 2 } all || all.Upper(1) - all.Lower(1) != 1)
            throw ExcelErrors.Invalid();
        for (var row = all.Lower(); row <= all.Upper(); row++)
            yield return (all[row, all.Lower(1)].ToDouble(), all[row, all.Upper(1)].ToDouble());
    }

    /// <summary>CREATE.OBJECT: a type, two corners as cells with distances in points from them, then what belongs to the type; gives the name of the object.</summary>
    async ValueTask<VbaValue> CreateAsync(Arguments a)
    {
        var type = await a.Whole(0);
        if (type < 1 || type >= objectTypes.Length || objectTypes[type].Length == 0)
            throw ExcelErrors.Invalid();
        var (from, to) = (First(await a.Cells(1)), First(await a.Cells(4)));
        // Its corners lie on whole pixels (measured).
        static double Edge(RangeObject cell, string side, double offset) => Pixels(cell.Call(side).ToDouble() + offset);
        var (left, top) = (Edge(from, "Left", await a.Number(2, 0)), Edge(from, "Top", await a.Number(3, 0)));
        var (right, bottom) = (Edge(to, "Left", await a.Number(5, 0)), Edge(to, "Top", await a.Number(6, 0)));
        var holder = Part(excel.ObjectOf(Front), objectTypes[type]);
        var (x, y, width, height) = (Math.Min(left, right), Math.Min(top, bottom), Math.Abs(right - left), Math.Abs(bottom - top));
        VbaObject made;
        switch (type)
        {
            case 1:
                made = (await Do(holder, "Add", left, top, right, bottom)).AsObject!;
                break;
            case 4:
                // A quarter of an ellipse in the box.
                made = OldObject.Of(Front.AddOutline([new(x, y, false, true), new(x + width * Bend, y, true, true), new(x + width, y + height * (1 - Bend), true, true), new(x + width, y + height, true, true)], false));
                break;
            case 5:
                {
                    // xy_series, fill, gallery_num, type_num, plot_visible: the chart shows the selected cells.
                    var source = excel.SelectedObject == null ? Selection() : null;
                    made = (await Do(holder, "Add", x, y, width, height)).AsObject!;
                    var chart = Part(made, "Chart");
                    if (source != null && !source.Area.IsSingleCell)
                        await Do(chart, "SetSourceData", source);
                    if (a.Has(9))
                        await ChartGalleries.ChooseAsync((ChartObject)chart, galleries[Math.Clamp(await a.Whole(9), 1, galleries.Length) - 1], await a.Whole(10, 1));
                    await PutEach(chart, a, 11, "PlotVisibleOnly");
                    break;
                }
            case 8:
                made = (await Do(holder, "Paste")).AsObject!;
                await Put(made, "Left", x);
                await Put(made, "Top", y);
                await Put(made, "Width", width);
                await Put(made, "Height", height);
                break;
            case 9 or 10:
                {
                    var points = Points(await a.At(7)).ToList();
                    if (points.Count < 2)
                        throw ExcelErrors.Invalid();
                    made = (await Do(holder, "Add", points[0].X, points[0].Y, points[1].X, points[1].Y, type == 9)).AsObject!;
                    foreach (var point in points.Skip(2))
                        await Do(made, "AddVertex", point.X, point.Y);
                    await Put(made, "Left", x);
                    await Put(made, "Top", y);
                    await Put(made, "Width", width);
                    await Put(made, "Height", height);
                    break;
                }
            default:
                made = (await Do(holder, "Add", x, y, width, height)).AsObject!;
                if (a.Has(7) && type is 6 or 7 or 11 or 12 or 13 or 14 or 19)
                    await Put(made, "Text", await a.Text(7));
                break;
        }
        if (type is 2 or 3 or 4 or 6 or 9 or 10 && a.Has(8) && !await a.Flag(8, true))
            await Put(Part(made, "Interior"), "ColorIndex", -4142);
        // It gets the word of old for its kind and is selected; the name comes in the user's language (measured).
        var drawing = ((IDrawn)made).Drawings[0];
        if (drawing.Control == null)
            drawing = Front.CountWithControls(drawing);
        if (ShapeNames.OfOld(drawing, objectWords[type]) is { } called)
            drawing.Name = called;
        await Do(OldObject.Of(drawing), "Select");
        excel.StartedPolygon = type is 9 or 10 ? drawing : null;
        return drawing.Name;
    }

    /// <summary>PATTERNS for objects: lines have a line and the head of an arrow, others a line, a shadow, an area and rounded corners.</summary>
    static async ValueTask ObjectLookAsync(VbaObject one, Arguments a)
    {
        await LineAsync(Part(one, "Border"), a);
        if (one is IDrawn { Drawings: { } all } && all.All(d => OldObject.KindOf(d) == "Line"))
        {
            // hwidth, hlength: 1 narrow or short, 2 medium, 3 wide or long; htype: 1 none, 2 open, 3 closed
            if (a.Has(4))
                await Put(one, "ArrowHeadWidth", await a.Whole(4) switch { 1 => 1, 3 => 3, _ => -4138 });
            if (a.Has(5))
                await Put(one, "ArrowHeadLength", await a.Whole(5) switch { 1 => 1, 3 => 3, _ => -4138 });
            if (a.Has(6))
                await Put(one, "ArrowHeadStyle", await a.Whole(6) switch { 1 => -4142, 2 => 2, _ => 3 });
            return;
        }
        if (a.Has(4))
            await Put(one, "Shadow", await a.Flag(4));
        await FillAsync(one, a, 5);
        if (a.Has(9))
            await Put(one, "RoundedCorners", await a.Flag(9));
    }

    /// <summary>Whether a polygon ends where it begins.</summary>
    static bool IsClosed(VbaObject polygon) => polygon.Call("Vertices").AsArray is { Rank: 2 } all && all[all.Lower(), all.Lower(1)].ToDouble() == all[all.Upper(), all.Lower(1)].ToDouble()
        && all[all.Lower(), all.Upper(1)].ToDouble() == all[all.Upper(), all.Upper(1)].ToDouble();

    /// <summary>GET.OBJECT: what an object is and shows, by the numbers of Excel 4.</summary>
    async ValueTask<VbaValue> ObjectFactAsync(Arguments a)
    {
        var na = VbaValue.Error(2042);
        var number = await a.Whole(0);
        VbaObject one;
        if (a.Has(1))
        {
            if (Objects(await a.Text(1)).FirstOrDefault() is not { } named)
                return VbaValue.Error(2015);
            one = OldObject.Of(named);
        }
        else if (ChosenObject is { } chosen)
            one = chosen;
        else
            return VbaValue.Error(2015);
        var drawing = ((IDrawn)one).Drawings[0];
        VbaValue start = a.Has(2) ? await a.Whole(2) : VbaValue.Missing, count = a.Has(3) ? await a.Whole(3) : VbaValue.Missing;
        VbaObject Written() => Part(one, "Characters", start, count);
        VbaValue Said(string member, VbaObject? of = null)
        {
            try
            {
                return (of ?? one).Call(member) is { IsObject: false, IsNull: false } value ? value.IsNumber ? VbaValue.Double(value.ToDouble()) : value : na;
            }
            catch (VbaException)
            {
                // The object has no such thing.
                return na;
            }
        }
        VbaValue Of(string part, string member)
        {
            try
            {
                return Said(member, part == "Font" ? Part(Written(), part) : Part(one, part));
            }
            catch (VbaException)
            {
                return na;
            }
        }
        VbaValue Flag(string member) => Said(member) is { IsError: false } told ? told : false;
        VbaValue Points(double value) => VbaValue.Double(Pixels(value));
        VbaValue Coded(VbaValue value, params ReadOnlySpan<(int From, int To)> codes)
        {
            if (value.IsError)
                return value;
            foreach (var (from, to) in codes)
            {
                if (value.ToInt32() == from)
                    return VbaValue.Double(to);
            }
            return value;
        }
        var kind = OldObject.KindOf(drawing);
        var isDrawn = kind is "Line" or "Rectangle" or "Oval" or "Arc" or "TextBox" or "Drawing" or "Picture" or "ChartObject" or "GroupObject";
        // The lines and areas of controls that have none to be set: as Excel says them (measured).
        if (number is >= 27 and <= 34 && kind is "Button" or "ListBox" or "ScrollBar" or "DropDown" or "Spinner" or "EditBox")
        {
            var (isGray, isList) = (kind == "Button", kind is "ListBox" or "DropDown" or "EditBox");
            return number switch { 27 => VbaValue.Double(isList ? 1 : 0), 28 => 1.0, 29 => VbaValue.Double(isList ? 0 : 1), 30 => 2.0, _ when !isGray => na, 32 => 1.0, _ => 0.0 };
        }
        if (number is >= 13 and <= 25 && kind is "ListBox" or "ScrollBar" or "DropDown" or "Spinner" or "EditBox")
            return na;
        if (number is >= 21 and <= 25 && kind is "CheckBox" or "OptionButton" or "Label" or "GroupBox")
            return number switch { 22 => 1.0, 23 => 2.0, 25 => false, _ => 0.0 };
        if (number is >= 31 and <= 34 && kind == "Line")
            return number < 33 ? 1.0 : 57.0;
        switch (number)
        {
            case 1:
                return VbaValue.Double(kind switch
                {
                    "Line" => 1, "Rectangle" => 2, "Oval" => 3, "Arc" => 4, "ChartObject" => 5, "TextBox" => 6, "Button" => 7, "Picture" => 8, "Drawing" => IsClosed(one) ? 9 : 10, "CheckBox" => 11,
                    "OptionButton" => 12, "EditBox" => 13, "Label" => 14, "DialogFrame" => 15, "Spinner" => 16, "ScrollBar" => 17, "ListBox" => 18, "GroupBox" => 19, "DropDown" => 20, _ => 21,
                });
            case 2:
                return Said("Locked");
            case 3:
                return Said("ZOrder");
            case 4 or 7:
                return one.Call(number == 4 ? "TopLeftCell" : "BottomRightCell").AsObject is RangeObject corner ? corner.Sheet.Address(corner.Area, true, true, ReferenceStyle.R1C1, culture: Letters) : na;
            case 5 or 6 or 8 or 9:
                {
                    var cell = (RangeObject)one.Call(number < 7 ? "TopLeftCell" : "BottomRightCell").AsObject!;
                    var (side, size) = number is 5 or 8 ? ("Left", "Width") : ("Top", "Height");
                    return VbaValue.Double(Pixels(one.Call(side).ToDouble() + (number > 7 ? one.Call(size).ToDouble() : 0)) - cell.Call(side).ToDouble());
                }
            case 10:
                return Said("OnAction") is { IsError: false } macro && macro.ToText().Length > 0 ? macro : false;
            case 11:
                return Said("Placement");
            case 12:
                {
                    if (Said("Text") is not { IsError: false } told)
                        return na;
                    var text = told.ToText();
                    var from = Math.Clamp(await a.Whole(2, 1) - 1, 0, text.Length);
                    return text.Substring(from, Math.Clamp(await a.Whole(3, 255), 0, text.Length - from));
                }
            case 13:
                return Of("Font", "Name");
            case 14:
                return Of("Font", "Size");
            case 15:
                return Of("Font", "Bold");
            case 16:
                return Of("Font", "Italic");
            case 17:
                return Of("Font", "Underline") is { IsError: false } line ? line.ToInt32() != -4142 : na;
            case 18:
                return Of("Font", "Strikethrough");
            case 19 or 20:
                return isDrawn ? na : Of("Font", number == 19 ? "OutlineFont" : "Shadow");
            case 21:
                return Coded(Of("Font", "ColorIndex"), (-4105, 0));
            case 22:
                return Coded(Said("HorizontalAlignment"), (-4131, 1), (-4108, 2), (-4152, 3), (-4130, 4));
            case 23:
                return Coded(Said("VerticalAlignment"), (-4160, 1), (-4108, 2), (-4107, 3), (-4130, 4));
            case 24:
                return Coded(Said("Orientation"), (-4128, 0), (-4166, 1), (-4171, 2), (-4170, 3));
            case 25:
                return Said("AutoSize");
            case 26:
                return Said("Visible") is { IsError: false } seen ? seen : na;
            case 27:
                return Of("Border", "LineStyle") is { IsError: false } style ? VbaValue.Double(style.ToInt32() switch { -4105 => 1, -4142 => 2, _ => 0 }) : na;
            case 28:
                return Coded(Of("Border", "LineStyle"), (-4105, 0), (-4142, 0), (1, 1), (-4115, 2), (-4118, 3), (4, 4), (5, 5), (-4126, 6), (-4125, 7), (-4124, 8));
            case 29:
                // The colors of a theme have no number (measured).
                return Of("Border", "ColorIndex") is { IsError: false } edge && edge.ToInt32() is not (-4105 or -4142) ? edge : isDrawn ? na : 0.0;
            case 30:
                return Coded(Of("Border", "Weight"), (-4138, 3));
            case 31:
                return isDrawn && Of("Interior", "ColorIndex") is { IsError: false } fill ? VbaValue.Double(fill.ToInt32() == -4142 ? 2 : 0) : na;
            case 32:
                return Coded(Of("Interior", "Pattern"), (-4142, 0), (-4105, isDrawn ? 1 : 0), (9, 2), (-4126, 3), (-4124, 4), (-4128, 5), (-4166, 6), (-4121, 7), (-4162, 8));
            case 33:
                return Numbered("ColorIndex");
            case 34:
                return Numbered("PatternColorIndex");
            case 35:
                return Coded(Said("ArrowHeadWidth"), (-4138, 2));
            case 36:
                return Coded(Said("ArrowHeadLength"), (-4138, 2));
            case 37:
                return Coded(Said("ArrowHeadStyle"), (-4142, 1));
            case 38:
                return isDrawn ? Flag("RoundedCorners") : na;
            case 39:
                return isDrawn ? Flag("Shadow") : na;
            case 40:
                return kind == "Line" ? true : Said("LockedText");
            case 41:
                return Said("PrintObject");
            case 42 or 52:
                return Points(one.Call("Left").ToDouble());
            case 43 or 53:
                return Points(one.Call("Top").ToDouble());
            case 44:
                return Points(one.Call("Left").ToDouble() + one.Call("Width").ToDouble());
            case 45:
                return Points(one.Call("Top").ToDouble() + one.Call("Height").ToDouble());
            case 46 or 47:
                // The number of vertices and the vertices: today's Excel tells them of none (measured).
                return na;
            case 48:
                return Said("LinkedCell") is { IsError: false } linked && linked.ToText().Length > 0 ? linked : false;
            case 49:
                return ShapeNames.Told(drawing).Split(' ')[^1] is var digits && int.TryParse(digits, NumberStyles.None, CultureInfo.InvariantCulture, out var id) ? VbaValue.Double(id) : VbaValue.Double(drawing.Number);
            case 50:
                // The first word of its name (measured).
                return drawing.Name.Split(' ')[0];
            case 51:
                return drawing.Name;
            case 54:
                return Points(one.Call("Left").ToDouble() + one.Call("Width").ToDouble()).ToDouble() - Pixels(one.Call("Left").ToDouble());
            case 55:
                return Points(one.Call("Top").ToDouble() + one.Call("Height").ToDouble()).ToDouble() - Pixels(one.Call("Top").ToDouble());
            case 56:
                return Said("Enabled") is { IsError: false } enabled ? enabled : true;
            case 57:
                return Key("Accelerator");
            case 58:
                return Said("DefaultButton");
            case 59:
                return Said("CancelButton");
            case 60:
                return Said("DismissButton");
            case 61:
                return Said("HelpButton");
            case 62:
                return Coded(Said("Value"), (-4146, 0));
            case 63:
                return Said("Min");
            case 64:
                return Said("Max");
            case 65:
                return Said("SmallChange");
            case 66:
                return Said("LargeChange");
            case 67:
                return Coded(Said("InputType"), (-4158, 1), (-4145, 3));
            case 68:
                return Said("MultiLine");
            case 69:
                return Said("DisplayVerticalScrollBar");
            case 70:
                return kind is "ListBox" or "DropDown" ? false : na;
            case 71:
                return Said("ListCount");
            case 72:
                // The line whose number is given, the first where none is; one that is not there is an error only where it was asked for (measured).
                return kind is "ListBox" or "DropDown" && await a.Whole(2, 1) is > 0 and var entry && Said("ListCount").ToInt32() >= entry ? one.Call("List", entry) : a.Has(2) ? VbaValue.Error(2015) : na;
            case 73:
                return Said("ListFillRange");
            case 74:
                return Said("DropDownLines");
            case 75:
                return Said("Display3DShading");
            case 76:
                return Key("PhoneticAccelerator");
            case 77:
                return Coded(Said("MultiSelect"), (-4142, 0), (-4154, 1), (3, 2));
            case 78:
                return kind == "ListBox" && Said("ListCount").ToInt32() > 0 ? one.Call("Selected") : na;
            default:
                return isDrawn ? na : VbaValue.Error(2015);
        }

        // The number of a color of the area.
        VbaValue Numbered(string member) => Of("Interior", member) is { IsError: false } color && color.ToInt32() is not (-4105 or -4142) ? color : isDrawn ? na : 0.0;

        // A key a control has, or FALSE.
        VbaValue Key(string member) => Said(member) is not { IsError: false } key ? na : key.ToText().Length > 0 ? key : false;
    }
}
