using FreeSlate;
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
        Is("a member over the others", "Oval 2,Rectangle: Rounded Corners 3,Rectangle 1", string.Join(",", group.Members.Select(m => m.Name)));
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

        Hits();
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
