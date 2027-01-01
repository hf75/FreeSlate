using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Edits;

/// <summary>What the mouse does to form controls in a window, and how it meets objects.</summary>
public sealed class ControlSteps : SmallSteps
{
    public override string Name => "controls";

    static readonly string[] Fruit = ["Apple", "Banana", "Cherry", "Date", "Elder", "Fig", "Grape", "Hazel", "Iris", "Juniper", "Kiwi", "Lemon"];

    public override void Run(string folder)
    {
        using var book = Workbook.Create("Controls");
        var sheet = book.Sheets[0];
        for (var i = 0; i < Fruit.Length; i++)
            sheet[i, 11] = Fruit[i];
        // Places in points: a pixel is three quarters of one.
        SheetControl Add(ControlKind kind, double x, double y, double width, double height) => sheet.AddControl(kind, x * 0.75, y * 0.75, width * 0.75, height * 0.75);
        var button = Add(ControlKind.Button, 80, 20, 100, 30);
        button.Drawing.Macro = "Go";
        var check = Add(ControlKind.CheckBox, 200, 20, 100, 30);
        check.LinkedCell = "A1";
        var box = Add(ControlKind.GroupBox, 80, 80, 200, 120);
        var (one, two) = (Add(ControlKind.OptionButton, 100, 110, 80, 30), Add(ControlKind.OptionButton, 100, 150, 80, 30));
        one.LinkedCell = "A2";
        var list = Add(ControlKind.ListBox, 320, 20, 120, 82);
        (list.InputRange, list.LinkedCell) = ("L1:L12", "A3");
        var drop = Add(ControlKind.DropDown, 480, 20, 120, 22);
        (drop.InputRange, drop.LinkedCell) = ("L1:L12", "A4");
        var bar = Add(ControlKind.ScrollBar, 320, 140, 20, 200);
        (bar.Maximum, bar.LargeChange, bar.LinkedCell) = (100, 10, "A5");
        var spin = Add(ControlKind.Spinner, 400, 140, 24, 40);
        (spin.Maximum, spin.LinkedCell) = (5, "A6");
        var window = new SheetWindow(sheet, 1000, 600);
        var (left, top) = (window.Bounds(new RangeRef(0, 0, 0, 0))!.Value.X, window.Bounds(new RangeRef(0, 0, 0, 0))!.Value.Y);
        SheetDrawing? Click(double x, double y, bool shift = false, bool ctrl = false)
        {
            window.Press(left + x, top + y, shift, ctrl);
            return window.Release(left + x, top + y);
        }
        ControlPart Part(double x, double y) => window.HitTest(left + x, top + y).Control;

        Is("the button's macro", "Go", window.HitTest(left + 100, top + 30).Macro);
        Is("a click calls it", true, Click(100, 30)?.Control?.Id == button.Id);
        window.Press(left + 100, top + 30);
        Is("let go beside the button", null, window.Release(left + 100, top + 400)?.Name);
        Click(280, 35);
        Is("a click on a check box's text", "TRUE", sheet.Text(0, 0));
        window.Press(left + 280, top + 35);
        window.Release(left + 280, top + 300);
        Is("let go beside it", "TRUE", sheet.Text(0, 0));
        Is("within the group box", WindowPart.Cell, window.HitTest(left + 220, top + 150).Part);
        Is("its line", box.Name, window.HitTest(left + 79, top + 150).Drawing?.Name);
        Is<(string?, string?)>("beside its line", (null, null), (window.HitTest(left + 81, top + 150).Drawing?.Name, window.HitTest(left + 76, top + 150).Drawing?.Name));
        Click(110, 165);
        Is("the second option", (ControlState.Off, ControlState.On, "2"), (one.State, two.State, sheet.Text(1, 0)));

        Is("the list's third entry", 3, window.HitTest(left + 340, top + 20 + 2 + 2 * 13 + 6).Entry);
        Click(340, 20 + 2 + 2 * 13 + 6);
        Is("is chosen", "3", sheet.Text(2, 0));
        Is("the list's lower arrow", ControlPart.Forth, Part(430, 95));
        Click(430, 95);
        Is("goes on by an entry", 2, list.FirstEntry);
        window.Press(left + 430, top + 95);
        for (var i = 0; i < 20; i++)
            window.Repeat();
        window.Release(left + 430, top + 95);
        Is("and held to the end", 7, list.FirstEntry);
        Is("the choice stays", 3, list.Value);
        list.Selection = ListSelection.Extended;
        Click(340, 20 + 8);
        Click(340, 20 + 8 + 26, shift: true);
        Is("with Shift", "7,8,9", string.Join(",", list.SelectedEntries));
        Click(340, 20 + 8 + 13, ctrl: true);
        Is("with Ctrl", "7,9", string.Join(",", list.SelectedEntries));

        Click(500, 30);
        Is("the drop-down list opens", drop.Id, window.OpenList?.Id ?? 0);
        Is("over the cells", 1, window.HitTest(left + 500, top + 50).Entry);
        window.Move(left + 500, top + 50 + 26);
        Is("the entry under the mouse", 3, window.MarkedEntry);
        Is("the other buttons do nothing over it", (true, drop.Id), (window.Press(left + 500, top + 50 + 26, button: FreeSlate.Vba.FormMouseButton.Right), window.OpenList?.Id ?? 0));
        window.Release(left + 500, top + 50 + 26);
        Is("its picture", true, window.Paint().Items.Count > 0);
        Click(500, 50 + 26);
        Is("is chosen and closes it", (3, true, "3"), (drop.Value, window.OpenList == null, sheet.Text(3, 0)));
        Click(500, 30);
        Is("a press beside it", true, window.Press(left + 700, top + 400));
        window.Release(left + 700, top + 400);
        Is("closes it alone", (true, 3), (window.OpenList == null, drop.Value));
        Is("beside controls", false, window.Press(left + 700, top + 400));

        Is("the bar's lower arrow", ControlPart.Forth, Part(330, 335));
        Click(330, 335);
        Is("a small step", "1", sheet.Text(4, 0));
        Is("its room", ControlPart.PageForth, Part(330, 250));
        Click(330, 250);
        Is("a large step", "11", sheet.Text(4, 0));
        sheet["A5"] = 0;
        Is("its thumb", ControlPart.Thumb, Part(330, 140 + 22 + 3));
        window.Press(left + 330, top + 140 + 22 + 3);
        window.Move(left + 330, top + 500);
        Is("pulled to the end", 100, bar.Value);
        window.Move(left + 330, top + 240);
        window.Release(left + 330, top + 240);
        Is("and to the middle", true, bar.Value is > 45 and < 55);
        for (var i = 0; i < 7; i++)
            Click(410, 145);
        Is("the spinner's upper arrow", "5", sheet.Text(5, 0));
        Click(410, 175);
        Is("its lower", "4", sheet.Text(5, 0));
        check.Enabled = false;
        Is("a control that takes no clicks", true, window.Press(left + 280, top + 35));
        window.Release(left + 280, top + 35);
        Is("stays as it is", "TRUE", sheet.Text(0, 0));
        sheet.Protect();
        Refused<InvalidOperationException>("a locked cell", () => Click(410, 145));
        Is("nothing changed", "4", sheet.Text(5, 0));

        // The pixels of new controls and of ones given another size, as Excel answered.
        var other = book.AddSheet("Pixels");
        foreach (var (x, size, wanted) in new[] { (10.5, 60.0, "9.75 60"), (10.6, 60, "10.5 60"), (0.6, 60, "0.75 60"), (9.75, 31.5, "9.75 32.25"), (200, 40, "199.5 40.5"), (60.6, 40, "60.75 39.75"), (10.2, 30.5, "9.75 30") })
        {
            var drawing = other.AddControl(ControlKind.Button, x, x, size, size).Drawing;
            Is($"at {x} of {size}", (wanted, wanted), (Where(drawing.Left, drawing.Width), Where(drawing.Top, drawing.Height)));
        }
        var sized = other.AddControl(ControlKind.Button, 100, 100, 60, 40).Drawing;
        sized.Left = 100.1;
        Is("moved between pixels", "100.1 60", Where(sized.Left, sized.Width));
        sized.Width = 30.375;
        Is("made wider then", "99.75 30", Where(sized.Left, sized.Width));
        sized.Left = 100.1;
        sized.Width = 30.4;
        Is("and a little more", "99.75 30.75", Where(sized.Left, sized.Width));
        FromRight();
        Damaged();

        static string Where(double at, double size) => FormattableString.Invariant($"{Math.Round(at, 3)} {Math.Round(size, 3)}");
    }

    /// <summary>On a sheet from right to left the parts of controls lie as in a mirror, and the mouse meets them there; a group is turned as a whole.</summary>
    void FromRight()
    {
        using var book = Workbook.Create("Sheet");
        var sheet = book.Sheets[0];
        for (var i = 1; i <= 9; i++)
            sheet[i - 1, 11] = "Entry " + i;
        sheet.View = sheet.View with { RightToLeft = true };
        var list = sheet.AddControl(ControlKind.ListBox, 60, 30, 90, 60);
        list.InputRange = "L1:L9";
        var drop = sheet.AddControl(ControlKind.DropDown, 60, 120, 90, 18);
        drop.InputRange = "L1:L9";
        var bar = sheet.AddControl(ControlKind.ScrollBar, 60, 150, 90, 18);
        (bar.Minimum, bar.Maximum, bar.SmallChange, bar.Value) = (0, 10, 1, 5);
        var group = sheet.Group(sheet.AddShape("rect", 200, 30, 30, 30), sheet.AddControl(ControlKind.CheckBox, 260, 30, 60, 18).Drawing);
        var window = new SheetWindow(sheet, 1000, 600);
        var right = window.Bounds(new RangeRef(0, 0, 0, 0))!.Value.Right;
        var top = window.Bounds(new RangeRef(0, 0, 0, 0))!.Value.Y;
        // Places count from the edge the columns begin at, as on another sheet.
        ControlPart At(double x, double y) => window.HitTest(right - x, top + y).Control;
        Is("turned: the list's bar is at its left", (ControlPart.Entry, ControlPart.Back), (At(80 + 10, 50), At(80 + 110, 45)));
        window.Press(right - 100, top + 40 + 2 + 13 + 6);
        window.Release(right - 100, top + 40 + 2 + 13 + 6);
        Is("an entry is chosen", 2, list.Value);
        window.Press(right - 190, top + 170);
        window.Release(right - 190, top + 170);
        Is("the drop-down list opens under its field", (drop.Id, 1), (window.OpenList?.Id ?? 0, window.HitTest(right - 100, top + 190).Entry));
        window.CloseList();
        window.Press(right - 195, top + 210);
        window.Release(right - 195, top + 210);
        Is("a scroll bar runs as elsewhere: its left arrow goes back", 4, bar.Value);
        var (shape, check) = (window.Bounds(group.Members[0])!.Value, window.Bounds(group.Members[1])!.Value);
        Is("a group is turned as a whole", "-427 -348", FormattableString.Invariant($"{Math.Round(shape.X - right)} {Math.Round(check.X - right)}"));
    }

    /// <summary>A control whose settings are damaged is what its shape in the VML says; one that says nothing of itself either is left out.</summary>
    void Damaged()
    {
        var saved = new MemoryStream();
        using (var book = Workbook.Create("Sheet"))
        {
            var list = book.Sheets[0].AddControl(ControlKind.ListBox, 20, 20, 90, 60);
            (list.InputRange, list.Value) = ("L1:L5", 2);
            book.Sheets[0].AddControl(ControlKind.CheckBox, 20, 100, 90, 20).State = ControlState.On;
            book.Save(saved);
        }
        foreach (var (what, settings) in new[] { ("that are no XML", "<formControlPr"), ("of a kind nobody knows", "<formControlPr xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" objectType=\"Dial\" fmlaRange=\"L1:L5\" sel=\"2\"/>") })
        {
            using var package = OpcPackage.Open(saved.ToArray());
            package.Replace(package.PartNames.First(n => n.Contains("/ctrlProps/", StringComparison.Ordinal)), System.Text.Encoding.UTF8.GetBytes(settings));
            var damaged = new MemoryStream();
            package.Save(damaged);
            using var book = Workbook.Open(damaged.ToArray());
            var sheet = book.Sheets[0];
            Is($"settings {what}", ("ListBox CheckBox", "L1:L5", 2, ControlState.On), (string.Join(' ', sheet.Controls.Select(c => c.Kind)), sheet.Controls[0].InputRange, sheet.Controls[0].Value, sheet.Controls[1].State));
            Is("the sheet shows them", true, new SheetWindow(sheet, 400, 300).Paint().Items.Count > 0);
        }

        // A drawing that is no XML takes its shapes along, but nothing that stands elsewhere too.
        saved = new MemoryStream();
        using (var book = Workbook.Create("Sheet"))
        {
            var sheet = book.Sheets[0];
            sheet["L1"] = "Apple";
            sheet.AddShape("rect", 200, 20, 60, 40);
            sheet.AddControl(ControlKind.CheckBox, 20, 100, 90, 20);
            sheet.AddEmbedded("words"u8.ToArray(), "words.txt", 20, 140);
            sheet.SetNote("B2", "a note");
            book.Save(saved);
        }
        using (var package = OpcPackage.Open(saved.ToArray()))
        {
            package.Replace("/xl/drawings/drawing1.xml", "<wsDr textlink=\"TxLink\" cameraTool"u8.ToArray());
            saved = new MemoryStream();
            package.Save(saved);
        }
        using (var book = Workbook.Open(saved.ToArray()))
        {
            var sheet = book.Sheets[0];
            Is("beside a damaged drawing", "Control Embedded", string.Join(' ', sheet.Drawings.Select(d => d.Kind)));
            Is("what is left is shown", true, new SheetWindow(sheet, 400, 300).Paint().Items.Count > 0);
            sheet.InsertRows(0, 1);
            sheet.SetRowHeight("3", 40);
            Is("and goes along with its cells", 139.5, sheet.Drawings[0].Top);
            saved = new MemoryStream();
            book.Save(saved);
            using var package = OpcPackage.Open(saved.ToArray());
            Is("the drawing is kept", "<wsDr textlink=\"TxLink\" cameraTool", System.Text.Encoding.UTF8.GetString(package.ReadBytes("/xl/drawings/drawing1.xml")));
        }
    }
}

/// <summary>
/// Objects turned, grown and in groups, and where a click in the window meets them: the places and sizes are what Excel's
/// interface said after the same steps, the hits what a click in its window chose.
/// </summary>
public sealed class GroupSteps : SmallSteps
{
    public override string Name => "groups";

    static string Where(SheetDrawing one)
    {
        static string N(double value) => Math.Round(value, 2).ToString("0.##", System.Globalization.CultureInfo.InvariantCulture);
        return $"{N(one.Left)},{N(one.Top)} {N(one.Width)}x{N(one.Height)}" + (one.Rotation != 0 ? $" turned {N(one.Rotation)}" : "") + (one.Flipped.Across ? " across" : "") + (one.Flipped.Down ? " down" : "");
    }

    static string All(SheetDrawing group) => string.Join("; ", group.Members.Select(Where));

    public override void Run(string folder)
    {
        using var book = Workbook.Create("Objects");
        var sheet = book.Sheets[0];
        var one = sheet.AddShape("rect", 400, 20, 100, 40);
        one.Rotation = 30;
        one.Width = 160;
        Is("a turned shape made wider", "395.98,35 160x40 turned 30", Where(one));
        one.Height = 60;
        Is("and higher", "390.98,33.66 160x60 turned 30", Where(one));
        one.Left = 420;
        one.Width = 80;
        Is("moved and made half as wide", "425.36,13.66 80x60 turned 30", Where(one));
        one.Delete();

        var (r, o, u) = (sheet.AddShape("rect", 100, 50, 80, 20), sheet.AddShape("ellipse", 200, 40, 40, 40), sheet.AddShape("roundRect", 150, 100, 60, 20));
        (r.Rotation, u.Rotation) = (90, 60);
        var arrow = sheet.AddShape("rightArrow", 300, 100, 60, 30);
        Refused<InvalidOperationException>("a group of one", () => sheet.Group(r));
        Refused<InvalidOperationException>("of one named twice", () => sheet.Group(r, r));
        var group = sheet.Group(r, o, u);
        Is("a group with one lying across", "130,20 110x120", Where(group));
        Is("its members", "100,50 80x20 turned 90; 200,40 40x40; 150,100 60x20 turned 60", All(group));
        group.Width = 220;
        Is("twice as wide", "110,40 80x40 turned 90; 270,40 80x40; 200,90 60x40 turned 60", All(group));
        group.Flip();
        Is("turned over", "290,40 80x40 turned 270; 130,40 80x40; 220,90 60x40 turned 300", All(group));
        group.Rotation = 20;
        Is("and turned", "291.41,71.99 80x40 turned 290; 141.06,17.26 80x40 turned 20; 209.14,91.61 60x40 turned 320", All(group));
        group.Members[2].Flip(down: true);
        Is("a member turned over", ("131.71,20.3 220x110 turned 20 across", "209.14,91.61 60x40 turned 40 down"), (Where(group), Where(group.Members[2])));
        Refused<InvalidOperationException>("a member's placement", () => group.Members[0].Placement = DrawingPlacement.Fixed);
        Refused<InvalidOperationException>("a member's lock", () => group.Members[0].Locked = false);
        group.Members[0].BringToFront();
        // The numbers go on where those of the first shape ended, though it is gone (measured).
        Is("a member over the others", "Oval 3,Rectangle: Rounded Corners 4,Rectangle 2", string.Join(",", group.Members.Select(m => m.Name)));
        Is("the group stays", 0, group.Index);
        group.Members[2].Delete();
        Is("one taken out", "130.4,27.73 150x90 turned 20 across", Where(group));
        group.Members[0].Delete();
        Is("with one left it is none", "209.14,91.61 60x40 turned 40 across down", Where(sheet.Drawings[0]));
        Is("in its place", (2, DrawingKind.Shape), (sheet.Drawings.Count, sheet.Drawings[0].Kind));

        var four = Enumerable.Range(0, 4).Select(i => sheet.AddShape("rect", 20 + 40 * i, 150, 30, 20)).ToList();
        group = sheet.Group(four[2], four[0]);
        Is("a group lies where its uppermost lay", (3, "20,150 110x20", $"{four[1].Name},{group.Name},{four[3].Name}"), (group.Index, Where(group), string.Join(",", sheet.Drawings.Skip(2).Select(d => d.Name))));
        var check = sheet.AddControl(ControlKind.CheckBox, 20, 200, 70, 20);
        check.Drawing.Width = 70.5;
        var beside = sheet.AddShape("rect", 100, 200, 50, 20);
        var mixed = sheet.Group(check.Drawing, beside);
        Is("a control and a shape", "19.5,199.5 130.5x20.5", Where(mixed));
        mixed.Left = 40;
        Is("moved", "40,199.5 70.5x20.25; 120.5,200 50x20", All(mixed));
        mixed.Width = 260;
        Is("wider", "40,199.5 140.46x20.25; 200.38,200 99.62x20", All(mixed));
        Refused<InvalidOperationException>("a control cannot be turned", () => mixed.Rotation = 10);
        Is("the control is the sheet's still", (1, check.Id), (sheet.Controls.Count, mixed.Members[0].Control?.Id ?? 0));
        var chart = sheet.AddChart(ChartKind.Column, "A1:B3", 20, 240, 120, 80);
        var with = sheet.Group(chart.Drawing, sheet.AddShape("rect", 160, 240, 30, 30));
        with.Width = 300;
        Is("a chart in a group", "20,240 211.76x80; 267.06,240 52.94x30", All(with));
        Refused<InvalidOperationException>("a chart cannot be turned", () => with.Rotation = 10);
        Is("its chart", 1, sheet.Charts.Count());
        sheet.Charts.Single().Kind = ChartKind.Funnel;
        Is("of another kind it stays in its place", ("20,240 211.76x80; 267.06,240 52.94x30", ChartKind.Funnel, 2), (All(with), sheet.Charts.Single().Kind, with.Members.Count));
        sheet.Charts.Single().Kind = ChartKind.Line;
        Is("and back", ("20,240 211.76x80; 267.06,240 52.94x30", ChartKind.Line), (All(with), with.Members[0].Chart!.Kind));
        var path = Path.Combine(folder, "groups.xlsx");
        book.Save(path);
        using (var again = Workbook.Open(path))
        {
            var kept = again.Sheets[0].Drawings;
            Is("kept in the file", string.Join("|", sheet.Drawings.Select(d => Where(d) + All(d))), string.Join("|", kept.Select(d => Where(d) + All(d))));
            Is("with its control", 1, again.Sheets[0].Controls.Count);
        }
        book.History.Begin("apart");
        var before = string.Join("|", sheet.Drawings.Select(d => Where(d) + All(d)));
        Is("taken apart", "40,199.5 140.46x20.25; 200.38,200 99.62x20", string.Join("; ", mixed.Ungroup().Select(Where)));
        Is("the control moves as before, the shape grows", (DrawingPlacement.Move, DrawingPlacement.MoveAndSize), (check.Drawing.Placement, sheet.Drawings.First(d => d.Name == beside.Name).Placement));
        with.Name = "With";
        with.Ungroup();
        Is("a chart of its own again", (0, 1), (sheet.Drawings.Count(d => d.Name == "With"), sheet.Charts.Count()));
        book.History.Undo();
        Is("undone", before, string.Join("|", sheet.Drawings.Select(d => Where(d) + All(d))));
        book.History.Begin("off the group");
        var alone = sheet.Charts.Single().MoveToNewSheet();
        Is("a chart that leaves its group for a sheet of its own", (1, 0, ChartKind.Line), (alone.Charts.Count(), sheet.Charts.Count(), alone.Charts.Single().Kind));
        Is("the shape stands alone", "267.06,240 52.94x30", Where(sheet.Drawings[^1]));
        book.History.Undo();
        Is("undone too", before, string.Join("|", sheet.Drawings.Select(d => Where(d) + All(d))));

        Layers();
        Hits();
    }

    /// <summary>
    /// Controls among the shapes of a group: they lie in it in their order, over a plate and beneath what lies over them
    /// (how they look then: tests/corpus/xlsx/view/o-objects, the sheet In groups).
    /// </summary>
    void Layers()
    {
        using var book = Workbook.Create("Layers", "Other");
        var (sheet, other) = (book.Sheets[0], book.Sheets[1]);
        for (var row = 0; row < 3; row++)
            sheet[row, 9] = "Entry " + (row + 1);
        var plate = sheet.AddShape("rect", 12, 15, 180, 105);
        var check = sheet.AddControl(ControlKind.CheckBox, 24, 24, 90, 18);
        var list = sheet.AddControl(ControlKind.DropDown, 24, 48, 90, 18);
        list.InputRange = "J1:J3";
        var option = sheet.AddControl(ControlKind.OptionButton, 24, 72, 90, 18);
        option.Drawing.Look.Fill = StyleColor.FromRgb(0xFFE699);
        var over = sheet.AddShape("rect", 90, 18, 60, 60);
        var (under, above) = (plate.Name, over.Name);
        var group = sheet.Group(plate, check.Drawing, list.Drawing, option.Drawing, over);
        Is("a control of a group is its member", (group.Name, true), (check.Drawing.Parent?.Name, option.Drawing.Look.Fill == StyleColor.FromRgb(0xFFE699)));
        var window = new SheetWindow(sheet, 600, 400);
        string Place(SheetDrawing one) => window.Bounds(one) is { } at ? FormattableString.Invariant($"{Math.Round(at.X)},{Math.Round(at.Y)} {Math.Round(at.Width)}x{Math.Round(at.Height)}") : "nowhere";
        Is("where they lie", "41,39 240x140; 57,51 120x24; 57,83 120x24; 57,115 120x24; 145,43 80x80", string.Join("; ", group.Members.Select(Place)));
        Is("and the group", "41,39 240x140", Place(group));
        string Met(double x, double y) => window.HitTest(x, y) is var hit ? $"{hit.Member?.Name} {hit.Control}" : "";
        Is("on the plate", $"{under} None", Met(50, 45));
        Is("on the check box", $"{check.Name} Face", Met(80, 60));
        Is("on what lies over it", $"{above} None", Met(160, 60));
        window.Open(list);
        Is("its list opens beneath it", (list.Name, 1), window.HitTest(80, 115) is var entry ? (entry.Drawing?.Name, entry.Entry) : default);
        window.CloseList();
        Is("closed, the option button is there", $"{option.Name} Face", Met(80, 120));
        sheet.MoveCells("A1:F12", other, "B3");
        Is("moved with its cells to another sheet", (0, 0, 3, 5), (sheet.Drawings.Count, sheet.Controls.Count, other.Controls.Count, other.Drawings.Single().Members.Count));
        other.Drawings[0].Delete();
        Is("gone with its controls", (0, 0), (other.Drawings.Count, other.Controls.Count));
    }

    void Hits()
    {
        using var book = Workbook.Create("Hits");
        var sheet = book.Sheets[0];
        const double Q = 0.75;
        SheetDrawing Shape(string preset, double x, double y, double width, double height) => sheet.AddShape(preset, x * Q, y * Q, width * Q, height * Q);
        sheet.AddLine(80 * Q, 100 * Q, 280 * Q, 100 * Q).Name = "line";
        sheet.AddLine(320 * Q, 60 * Q, 420 * Q, 160 * Q).Name = "slope";
        var hollow = Shape("rect", 80, 200, 200, 80);
        (hollow.Name, hollow.Look.Filled) = ("hollow", false);
        Shape("rect", 320, 200, 100, 80).Name = "full";
        var text = sheet.AddTextBox("Some text here", 80 * Q, 320 * Q, 200 * Q, 60 * Q);
        (text.Name, text.Look.Filled) = ("text", false);
        var group = sheet.Group(Shape("rect", 460, 60, 60, 60), Shape("ellipse", 580, 60, 60, 60));
        group.Name = "group";
        var turned = Shape("rect", 600, 200, 160, 40);
        (turned.Name, turned.Rotation) = ("turned", 45);
        var round = Shape("roundRect", 460, 320, 100, 60);
        round.Name = "round";
        Shape("frame", 600, 340, 100, 80).Name = "frame";
        foreach (var zoom in new[] { 100, 200 })
        {
            var window = new SheetWindow(sheet, 1700, 900) { Zoom = zoom };
            var first = window.Bounds(new RangeRef(0, 0, 0, 0))!.Value;
            // Objects begin a pixel left of their cells; a place is one at 100 percent, and pixels of the screen beside it.
            WindowHit Met(double x, double y, double beside = 0, double below = 0) => window.HitTest(first.X - 1 + x * zoom / 100 + beside, first.Y + y * zoom / 100 + below);
            string At(double x, double y, double beside = 0, double below = 0) => Met(x, y, beside, below).Drawing?.Name ?? "";
            void Same(string what, string expected, params string[] got) => Is($"{what} at {zoom}", expected, string.Join(",", got));
            var more = zoom == 200 ? 1 : 0;
            Same("a line from above and below", "line,,line,", At(180, 100, 0, -10), At(180, 100, 0, -12), At(180, 100, 0, 7 + more), At(180, 100, 0, 8 + more));
            Same("its end", "line,", At(80, 100), At(80, 100, -1));
            Same("a slope", "slope,slope,", At(370, 110, 8), At(370, 110, 12), At(370, 110, 20));
            Same("a hollow shape inside", "hollow,hollow,", At(80, 240), At(80, 240, 8 + more), At(80, 240, 9 + more));
            Same("and outside", "hollow,", At(80, 240, -9 - more), At(80, 240, zoom == 200 ? -12 : -10));
            Same("a full one", "full,full,", At(320, 240, 30), At(320, 240, -6 - more), At(320, 240, -7 - more));
            Same("a text in a hollow box", "text,text,text", At(100, 335), At(260, 335), At(100, 328));
            Same("a group", "group,,,group", At(490, 90), At(550, 90), At(583, 63), At(610, 90));
            Same("a member of it", group.Members[1].Name, Met(610, 90).Member?.Name ?? "");
            Same("a turned shape", "turned,,turned,turned", At(680, 220), At(610, 210), At(640, 180), At(720, 260));
            Same("a rounded corner", "round,round,round", At(461, 321), At(466, 326), At(510, 350));
            Same("a frame", ",frame", At(650, 380), At(604, 380));
        }
    }
}

/// <summary>Objects over columns and rows that are given other sizes, by how they are placed: Excel's places and sizes in columns of 60 and rows of 15 points.</summary>
public sealed class ObjectPlaceSteps : SmallSteps
{
    public override string Name => "places";

    public override void Run(string folder)
    {
        using var book = Workbook.Create("Sheet1");
        book.Culture = Culture.DeDE;
        var sheet = book.Sheets[0];
        const double w = 60, h = 15;
        Is("the size of a cell", (0.0, 0.0, w, h), (0.0, 0.0, sheet.AddShape("rect", 0, 0, w, h).Width, h));
        var all = new List<(string Name, SheetDrawing Object)>();
        foreach (var placement in (DrawingPlacement[])[DrawingPlacement.MoveAndSize, DrawingPlacement.Move, DrawingPlacement.Fixed])
        {
            foreach (var (name, x, wide) in new[] { ("quarter C to half D", 2.25, 1.25), ("half C to its end", 2.5, 0.5), ("D", 3.25, 0.5) })
            {
                var shape = sheet.AddShape("rect", x * w, x * h, wide * w, wide * h);
                shape.Placement = placement;
                all.Add(($"{placement} {name}", shape));
            }
        }
        all.Add(("check box", sheet.AddControl(ControlKind.CheckBox, 2.25 * w, 2.25 * h, 1.25 * w, 1.25 * h).Drawing));
        all.Add(("button", sheet.AddControl(ControlKind.Button, 2.25 * w, 2.25 * h, 1.25 * w, 1.25 * h).Drawing));
        string Where(SheetDrawing d) => FormattableString.Invariant($"{Math.Round(d.Left / w, 4)}+{Math.Round(d.Width / w, 4)}, {Math.Round(d.Top / h, 4)}+{Math.Round(d.Height / h, 4)}");
        var first = all.ToDictionary(o => o.Name, o => Where(o.Object));
        void Tell(string what, params string[] moved)
        {
            var wanted = new Dictionary<string, string>(first);
            foreach (var line in moved)
                wanted[line[..line.IndexOf(':')]] = line[(line.IndexOf(':') + 2)..];
            foreach (var (name, shape) in all)
                Is($"{what}: {name}", wanted[name], Where(shape));
        }
        Is("a quarter", "2.25+1.25, 2.25+1.25", first["Move quarter C to half D"]);
        var own = sheet.ColumnWidth(2);
        sheet.SetColumnWidth("C", own * 2);
        Tell("C wide", "MoveAndSize quarter C to half D: 2.25+2.1875, 2.25+1.25", "MoveAndSize half C to its end: 2.5+1.4375, 2.5+0.5", "MoveAndSize D: 4.1875+0.5, 3.25+0.5", "Move D: 4.1875+0.5, 3.25+0.5",
            "button: 2.25+2.1875, 2.25+1.25");
        sheet.SetColumnWidth("C", own);
        Tell("as before");
        sheet.SetColumnWidth("C", 1);
        Tell("C tiny", "MoveAndSize quarter C to half D: 2.15+0.5, 2.25+1.25", "MoveAndSize half C to its end: 2.15+0, 2.5+0.5", "MoveAndSize D: 2.4+0.5, 3.25+0.5", "Move quarter C to half D: 2.15+1.25, 2.25+1.25",
            "Move half C to its end: 2.15+0.5, 2.5+0.5", "Move D: 2.4+0.5, 3.25+0.5", "check box: 2.15+1.25, 2.25+1.25", "button: 2.15+0.5, 2.25+1.25");
        sheet.SetColumnWidth("C", own);
        Tell("as before again");
        book.History.Begin("hidden");
        sheet.HideColumns(2, 2);
        Tell("C hidden", "MoveAndSize quarter C to half D: 2+0.5, 2.25+1.25", "MoveAndSize half C to its end: 2+0, 2.5+0.5", "MoveAndSize D: 2.25+0.5, 3.25+0.5", "Move quarter C to half D: 2+1.25, 2.25+1.25",
            "Move half C to its end: 2+0.5, 2.5+0.5", "Move D: 2.25+0.5, 3.25+0.5", "check box: 2+1.25, 2.25+1.25", "button: 2+0.5, 2.25+1.25");
        book.History.Undo();
        Tell("undone");
        book.History.Redo();
        sheet.ShowColumns(2, 2);
        Tell("shown");
        sheet.SetColumnWidth("A", own * 2);
        Tell("A wide", [.. all.Where(o => !o.Name.StartsWith("Fixed", StringComparison.Ordinal)).Select(o => (o.Name, At: first[o.Name].Split('+', 2)))
            .Select(o => FormattableString.Invariant($"{o.Name}: {Math.Round(double.Parse(o.At[0], System.Globalization.CultureInfo.InvariantCulture) + 0.9375, 4)}+{o.At[1]}"))]);
        sheet.SetColumnWidth("A", own);
        sheet.SetRowHeight("3", 7.5);
        Tell("row 3 half as high", "MoveAndSize quarter C to half D: 2.25+1.25, 2.25+0.75", "MoveAndSize half C to its end: 2.5+0.5, 2.5+0", "MoveAndSize D: 3.25+0.5, 2.75+0.5", "Move D: 3.25+0.5, 2.75+0.5", "button: 2.25+1.25, 2.25+0.75");
        sheet.SetRowHeight("3", 15);
        sheet.HideRows(2, 2);
        Tell("row 3 hidden", "MoveAndSize quarter C to half D: 2.25+1.25, 2+0.5", "MoveAndSize half C to its end: 2.5+0.5, 2+0", "MoveAndSize D: 3.25+0.5, 2.25+0.5", "Move quarter C to half D: 2.25+1.25, 2+1.25",
            "Move half C to its end: 2.5+0.5, 2+0.5", "Move D: 3.25+0.5, 2.25+0.5", "check box: 2.25+1.25, 2+1.25", "button: 2.25+1.25, 2+0.5");
        sheet.ShowRows(2, 2);
        Tell("shown again");
        // A row that grows with what is written in it.
        sheet.Format("C1", new FormatChange { FontSize = 40 });
        Is("beneath a row that has grown", (first["Move D"].Split(", ")[0], 0.5), (Where(all[5].Object).Split(", ")[0], Math.Round(all[5].Object.Height / h, 4)));
        Is("does not move", first["Fixed D"], Where(all[8].Object));
        var path = Path.Combine(folder, "places.xlsx");
        book.Save(path);
        using var again = Workbook.Open(path);
        again.Culture = Culture.DeDE;
        Is("saved", string.Join("; ", all.Select(o => Where(o.Object))), string.Join("; ", again.Sheets[0].Drawings.Skip(1).Select(Where)));
    }
}

/// <summary>Texts that shapes and buttons take from cells.</summary>
public sealed class LinkedTextSteps : SmallSteps
{
    public override string Name => "linked";

    public override void Run(string folder)
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        book.Culture = Culture.DeDE;
        var other = book.AddSheet("Other");
        sheet["A1"] = 1234.5;
        sheet.SetNumberFormat("A1", "#,##0.00");
        sheet["A2"] = "two\nlines";
        sheet.SetFormula("A3", "1/3");
        book.Calculate();
        other["B2"] = "elsewhere";
        book.Names.Set("Named", "Sheet1!$A$2:$A$3");
        var shape = sheet.AddShape("rect", 200, 10, 100, 40, "own");
        var button = sheet.AddControl(ControlKind.Button, 200, 60, 100, 24);
        Is("no cell", ("", ""), (shape.Formula, button.Drawing.Formula));
        shape.Formula = "=$A$1";
        Is("the text of the cell", ("$A$1", "1.234,50"), (shape.Formula, shape.Text));
        sheet["A1"] = 99;
        Is("follows its value", "99,00", shape.Text);
        shape.Formula = "A3";
        Is("eleven characters", "0,333333333", shape.Text);
        shape.Formula = "Named";
        Is("the first cell of a name", "two\nlines", shape.Text);
        shape.Formula = "Other!$B$2";
        Is("another sheet's", "elsewhere", shape.Text);
        shape.Formula = "$A$9";
        Is("an empty cell", " ", shape.Text);
        foreach (var wrong in new[] { "=$A$1&\"x\"", "=SUM(A1:A2)", "=1", "=$A$1,$A$3", "=Nowhere", "=[1]X!A1" })
            Refused<InvalidOperationException>(wrong, () => shape.Formula = wrong);
        Is("stays as it was", "$A$9", shape.Formula);
        Refused<InvalidOperationException>("a line has none", () => sheet.AddLine(10, 200, 60, 220).Formula = "=$A$1");
        Refused<InvalidOperationException>("a check box has none", () => sheet.AddControl(ControlKind.CheckBox, 200, 100, 80, 20).Drawing.Formula = "=$A$1");

        // The font is the cell's of the moment it was linked.
        sheet.Format("A1", new FormatChange { Bold = true, FontSize = 14 });
        shape.Formula = "=$A$1";
        Is("the cell's font", (true, 14.0), (shape.Paragraphs()[0].Font.Bold, shape.Paragraphs()[0].Font.Size));
        sheet.Format("A1", new FormatChange { Bold = false });
        Is("is its own", true, shape.Paragraphs()[0].Font.Bold);
        button.Drawing.Formula = "=$A$1";
        Is("a button's", ("$A$1", "99,00"), (button.Drawing.Formula, button.Text));

        book.History.Begin("rows");
        sheet.InsertRows(0, 2);
        Is("rows put in", ("$A$3", "$A$3", "99,00"), (shape.Formula, button.Drawing.Formula, shape.Text));
        book.History.Undo();
        Is("undone", ("$A$1", "$A$1"), (shape.Formula, button.Drawing.Formula));
        var beside = sheet.AddShape("rect", 320, 10, 60, 40);
        beside.Formula = "Other!$B$2";
        book.RenameSheet(other, "My other");
        Is("its sheet renamed", "'My other'!$B$2", beside.Formula);
        var group = sheet.Group(shape, beside);
        sheet["A1"] = 7;
        Is("in a group", "7,00|elsewhere", string.Join("|", group.Members.Select(m => m.Text)));

        var path = Path.Combine(folder, "linked.xlsx");
        book.Save(path);
        using (var again = Workbook.Open(path))
        {
            again.Culture = Culture.DeDE;
            var kept = again.Sheets[0].Drawings;
            Is("kept in the file", "$A$1 7,00|'My other'!$B$2 elsewhere", string.Join("|", kept[^1].Members.Select(m => $"{m.Formula} {m.Text}")));
            Is("with the button", ("$A$1", "7,00"), (again.Sheets[0].Controls[0].Drawing.Formula, again.Sheets[0].Controls[0].Text));
        }
        using (var zip = System.IO.Compression.ZipFile.OpenRead(path))
        using (var reader = new StreamReader(zip.GetEntry("xl/drawings/drawing1.xml")!.Open()))
            Is("the file has the text of now", true, reader.ReadToEnd().Contains("<a:t>7,00</a:t>", StringComparison.Ordinal));
        sheet.DeleteRows(0, 1);
        Is("the cell gone", ("#REF!", "7,00"), (group.Members[0].Formula, group.Members[0].Text));
        group.Members[1].Formula = "";
        Is("on its own again", ("", "elsewhere"), (group.Members[1].Formula, group.Members[1].Text));
        other["B2"] = "changed";
        Is("and stays", "elsewhere", group.Members[1].Text);
    }
}
