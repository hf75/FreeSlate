using FreeSlate;
using FreeSlate.Rendering;
using FreeSlate.Skia;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using XlsxCheck.Vba;

namespace XlsxCheck.ActiveX;

// Controls worked by the mouse and the keys in the window of their sheet, with macros and without.
public sealed partial class ActiveXSteps
{
    /// <summary>A window over a sheet and a user in front of it, who works controls by their names; each click is a step of the history.</summary>
    sealed class User(Worksheet sheet, int zoom = 100, double dpi = 96)
    {
        public SheetWindow Window { get; } = new(sheet, 1600, 1400, dpi) { Zoom = zoom };

        double Scale => zoom / 100.0 * dpi / 96;

        /// <summary>A place in a control, in pixels of 96 to the inch from its left top.</summary>
        public (double X, double Y) At(string name, double x, double y) =>
            Window.Bounds(sheet.Drawings.First(d => d.Name == name)) is { } box ? (box.X + x * Scale + 0.5, box.Y + y * Scale + 0.5) : throw new InvalidOperationException(name + " does not show.");

        public bool Press(string name, double x, double y, bool shift = false, bool ctrl = false, bool twice = false)
        {
            sheet.Workbook.History.Begin(name);
            var (across, down) = At(name, x, y);
            return Window.Press(across, down, shift, ctrl, twice);
        }

        public void Release(string name, double x, double y)
        {
            var (across, down) = At(name, x, y);
            Window.Release(across, down);
        }

        public void Click(string name, double x = 6, double y = 9, bool shift = false, bool ctrl = false)
        {
            Press(name, x, y, shift, ctrl);
            Release(name, x, y);
        }

        public void Key(int key, bool shift = false, bool ctrl = false)
        {
            Window.Key(key, shift, ctrl);
            Window.KeyUp(key, shift, ctrl);
        }

        public void Type(string text)
        {
            foreach (var letter in text)
            {
                Window.Key(char.ToUpperInvariant(letter));
                Window.Type(letter.ToString());
                Window.KeyUp(char.ToUpperInvariant(letter));
            }
        }

        /// <summary>The words drawn as such: those of the cells, and of controls that are drawn as they are now.</summary>
        public string Sees() => string.Join(' ', All(Window.Paint().Items).OfType<TextItem>().Select(t => t.Text));

        /// <summary>What a control at work looks like, as one text; "" for one drawn by the picture of its file.</summary>
        public string Looks(string name)
        {
            var box = Window.Bounds(sheet.Drawings.First(d => d.Name == name))!.Value;
            return string.Join(' ', Moved(Window.Paint().Items).Where(m => Math.Abs(m.Transform.E * dpi / 96 - box.X) < 1.01 && Math.Abs(m.Transform.F * dpi / 96 - box.Y) < 1.01 && !m.Items.Exists(i => i is DefsItem or MarkupItem or BoxItem))
                .SelectMany(m => m.Items).Select(i => i.ToString()));
        }

        static IEnumerable<TransformItem> Moved(IEnumerable<SceneItem> items) => items.SelectMany(item => item switch { TransformItem moved => [moved], IHoldsItems inner => Moved(inner.Items), _ => (IEnumerable<TransformItem>)[] });
    }

    /// <summary>Draws a window before anyone works its controls, and with several at work, at two sizes.</summary>
    internal static void Show(string folder)
    {
        Directory.CreateDirectory(folder);
        foreach (var zoom in (int[])[100, 150])
        {
            using var book = All();
            var user = new User(book.Sheets[0], zoom);
            user.Window.Resize(420 * zoom / 100, 760 * zoom / 100);
            void Keep(string name) => File.WriteAllBytes(Path.Combine(folder, $"ax-{zoom}-{name}.png"), SkiaScene.Png(user.Window.Paint()));
            Keep("before");
            foreach (var name in (string[])["CheckBox1", "ToggleButton1", "OptionButton1"])
                user.Click(name);
            user.Click("ListBox1", 20, 2 + 2 * 18 + 8);
            user.Click("SpinButton1", 5, 5);
            user.Click("TextBox1", 90, 8);
            user.Type(" and more");
            Keep("text");
            user.Click("ComboBox1", 88, 8);
            Keep("list");
            user.Press("CommandButton1", 20, 10);
            Keep("pressed");
        }
    }

    /// <summary>The workbook with all of them after a user worked some, and two of them in a group.</summary>
    internal static Workbook Used()
    {
        var book = All();
        var sheet = book.Sheets[0];
        var user = new User(sheet);
        foreach (var name in (string[])["CheckBox1", "ToggleButton1", "OptionButton1"])
            user.Click(name);
        user.Click("ListBox1", 20, 2 + 2 * 18 + 8);
        user.Click("SpinButton1", 5, 5);
        user.Click("TextBox1", 90, 8);
        user.Type(" and more");
        user.Window.Leave();
        sheet.Group(sheet.Drawings.First(d => d.Name == "CheckBox1"), sheet.Drawings.First(d => d.Name == "CommandButton1"));
        return book;
    }

    static object? Value(Worksheet sheet, string name) => SheetFormSteps.Control(sheet, name).Value;

    void Worked()
    {
        using var book = All();
        var sheet = book.Sheets[0];
        book.History.Begin("Two more");
        var (one, two) = (sheet.AddActiveX(VbaControlKind.OptionButton, 260, 6, name: "One"), sheet.AddActiveX(VbaControlKind.OptionButton, 260, 30, name: "Two"));
        (one.LinkedCell, two.LinkedCell) = ("J3", "J4");
        var user = new User(sheet);
        var window = user.Window;

        user.Click("CheckBox1");
        Is("a click on a check box", ("FALSE", false, "CheckBox1"), (sheet["J1"].ToString(), (bool?)Value(sheet, "CheckBox1"), window.Focus?.Name));
        Is("is a step", "CheckBox1", book.History.Steps[0]);
        var off = user.Looks("CheckBox1");
        book.History.Undo();
        Is("that is undone", ("TRUE", true, false), (sheet["J1"].ToString(), (bool?)Value(sheet, "CheckBox1"), off == user.Looks("CheckBox1")));
        book.History.Redo();
        Is("and done again", ("FALSE", false, true), (sheet["J1"].ToString(), (bool?)Value(sheet, "CheckBox1"), off == user.Looks("CheckBox1")));
        user.Key(32);
        Is("the space bar turns it too", ("TRUE", true), (sheet["J1"].ToString(), (bool?)Value(sheet, "CheckBox1")));

        var steps = book.History.Steps.Count;
        user.Press("CommandButton1", 20, 10);
        var pressed = user.Looks("CommandButton1");
        user.Release("CommandButton1", 20, 10);
        Is("a button that is held looks so", (true, false), (user.Looks("CommandButton1").Length > 0, pressed == user.Looks("CommandButton1")));
        Is("a click on it changes nothing", steps, book.History.Steps.Count);

        user.Click("Two");
        Is("an option button", "FALSE TRUE False True", $"{sheet["J3"]} {sheet["J4"]} {one.Value} {two.Value}");
        user.Click("One");
        Is("and the other of its group", "TRUE FALSE True False", $"{sheet["J3"]} {sheet["J4"]} {one.Value} {two.Value}");
        user.Click("ToggleButton1");
        Is("a toggle button", true, (bool?)Value(sheet, "ToggleButton1"));

        // Lists, whose rows are 18 pixels high in this font.
        user.Click("ListBox1", 20, 2 + 2 * 18 + 8);
        Is("an entry of a list", "Entry 3", (string?)Value(sheet, "ListBox1"));
        user.Key(40);
        Is("the next one by the arrow", "Entry 4", (string?)Value(sheet, "ListBox1"));
        var combo = sheet.Drawings.First(d => d.Name == "ComboBox1");
        var (wide, high) = (combo.Width * 4 / 3, combo.Height * 4 / 3);
        var closed = user.Sees().Split("Entry 3").Length;
        user.Click("ComboBox1", wide - 8, 8);
        Is("a combo box drops its list", closed + 1, user.Sees().Split("Entry 3").Length);
        var (x, y) = user.At("ComboBox1", 12, high + 2 + 2 * 18 + 8);
        Is("which lies over the cells", "ComboBox1", window.HitTest(x, y).Drawing?.Name);
        Is("the row under the mouse", (true, false), (window.Move(x, y), window.Move(x + 1, y)));
        user.Click("ComboBox1", 12, high + 2 + 2 * 18 + 8);
        Is("a row of it is chosen", ("Entry 3", closed + 1), ((string?)Value(sheet, "ComboBox1"), user.Sees().Split("Entry 3").Length));
        Is("and it is closed", "ListBox1", window.HitTest(x, y).Drawing?.Name);

        // What goes up and down.
        var bar = sheet.Drawings.First(d => d.Name == "ScrollBar1");
        user.Press("ScrollBar1", 6, bar.Height * 4 / 3 - 6);
        Is("the lower arrow of a scroll bar", ("1", 1), (sheet["J2"].ToString(), (int?)Value(sheet, "ScrollBar1")));
        for (var i = 0; i < 4; i++)
            window.Repeat();
        user.Release("ScrollBar1", 6, bar.Height * 4 / 3 - 6);
        Is("held", ("5", false), (sheet["J2"].ToString(), window.Repeat()));
        user.Click("SpinButton1", 5, 5);
        Is("the upper arrow of a spin button", 1, (int?)Value(sheet, "SpinButton1"));

        // Texts.
        user.Press("TextBox1", 60, 8);
        user.Release("TextBox1", 60, 8);
        user.Key(35);
        var field = window.Bounds(sheet.Drawings.First(d => d.Name == "TextBox1"))!.Value;
        Is("the line that blinks", "", window.Caret is { } caret ? field.Contains(caret.X, caret.Y + caret.Height / 2) ? "" : $"{caret} {field}" : "none");
        user.Type(" more");
        user.Key(8);
        Is("typed into a box", "Some text mor", (string?)Value(sheet, "TextBox1"));
        Is("it shows", true, user.Sees().Contains("Some text mor", StringComparison.Ordinal));
        book.History.Undo();
        Is("all that was typed is one step", ("Some text", true), ((string?)Value(sheet, "TextBox1"), !user.Sees().Contains("Some text mor", StringComparison.Ordinal)));
        book.History.Redo();
        user.Press("TextBox1", 12, 8, twice: true);
        user.Release("TextBox1", 12, 8);
        Is("a word chosen has no line", null, window.Caret);
        user.Key('X', ctrl: true);
        user.Key(35);
        user.Key('V', ctrl: true);
        Is("cut and put in again", "text morSome ", (string?)Value(sheet, "TextBox1"));

        Is("beside them", (false, null), (window.Press(user.At("TextBox1", 600, 8).X, user.At("TextBox1", 0, 8).Y), window.Focus?.Name));
        Is("the keys are the program's", (false, false), (window.Key(65), window.Type("a")));
        Is("and the text is seen in the file's picture", true, Words(sheet).Contains("text morSome", StringComparison.Ordinal));
        window.DesignMode = true;
        Is("as objects", (false, "CheckBox1"), (user.Press("CheckBox1", 6, 9), window.HitTest(user.At("CheckBox1", 6, 9).X, user.At("CheckBox1", 6, 9).Y).Drawing?.Name));
        window.DesignMode = false;

        using var read = Workbook.Open(book.ToArray());
        Is("saved", "True Entry 3 Entry 4 text morSome  5 1 True", string.Join(' ', new[] { "CheckBox1", "ComboBox1", "ListBox1", "TextBox1", "ScrollBar1", "SpinButton1", "One" }.Select(n => Value(read.Sheets[0], n))));
        var next = new User(read.Sheets[0]);
        next.Click("ComboBox1", wide - 8, 8);
        next.Key(40);
        next.Key(13);
        next.Click("TextBox1");
        Is("a list goes on from the entry of the file", "Entry 4", (string?)Value(read.Sheets[0], "ComboBox1"));
        while (book.History.Undo())
        {
        }
        Is("all undone", "True Entry 2  Some text 0 0", string.Join(' ', new[] { "CheckBox1", "ComboBox1", "ListBox1", "TextBox1", "ScrollBar1", "SpinButton1" }.Select(n => Value(sheet, n))));
    }

    /// <summary>The wheel over lists and texts, and the other buttons of the mouse.</summary>
    void Turned()
    {
        var workbook = SheetFormSteps.Make();
        var (book, sheet) = (workbook.Book, workbook.Book.Sheets[0]);
        book.Macros![sheet.CodeName!]!.Code += """

            Private Sub Go_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
                Range("K1").Value = Range("K1").Value & "down" & Button & " "
            End Sub
            Private Sub Go_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
                Range("K1").Value = Range("K1").Value & "up" & Button & " "
            End Sub
            """.ReplaceLineEndings("\r\n");
        for (var i = 0; i < 40; i++)
            (sheet[i, 51], sheet[i, 52]) = ($"Row {i + 1}.", $"Other {i + 1}.");
        var (list, text) = (sheet.AddActiveX(VbaControlKind.ListBox, 300, 6, name: "Entries"), sheet.AddActiveX(VbaControlKind.TextBox, 300, 200, name: "Lines"));
        list.InputRange = "AZ1:AZ40";
        text["MultiLine"] = true;
        text.Value = string.Join("\r\n", Enumerable.Range(1, 30).Select(i => $"Line {i}"));
        var plain = sheet.AddControl(ControlKind.ListBox, 500, 6, 80, 60);
        plain.InputRange = "BA1:BA40";
        var user = new User(sheet);
        var window = user.Window;
        bool Turn(string name, int notches) => user.At(name, 20, 8) is var (x, y) && window.Wheel(x, y, notches);

        string Seen(params string[] words) => string.Join(' ', words.Where(w => user.Sees().Contains(w, StringComparison.Ordinal)));
        Is("the wheel over it", true, Turn("Entries", 1));
        Is("goes three rows on", "Row 4. Other 1.", Seen("Row 1.", "Row 3.", "Row 4.", "Other 1."));
        Is("and no row is chosen", "", $"{SheetFormSteps.Control(sheet, "Entries").Value}");
        Turn("Entries", 100);
        Is("to its last row", "Row 40.", Seen("Row 1.", "Row 4.", "Row 40."));
        Turn("Entries", -100);
        Is("and back", "Row 1. Row 3.", Seen("Row 1.", "Row 3.", "Row 40."));
        Is("over a text of several lines", (true, "Line 7"), (Turn("Lines", 2), Seen("Line 6", "Line 7")));
        Is("over a button it is the cells'", false, Turn("Go", 1));
        Is("and over a list of a form, as in Excel", false, Turn(plain.Drawing.Name, 1));
        Is("and beside them", false, window.Wheel(1500, 900, 1));

        var choice = sheet.Drawings.First(d => d.Name == "Choice");
        user.Click("Choice", choice.Width * 4 / 3 - 8, 8);
        Is("a dropped list has the wheel, wherever the mouse is", true, window.Wheel(1500, 900, 1));
        Is("and is open still", "Choice", window.HitTest(user.At("Choice", 12, choice.Height * 4 / 3 + 8).X, user.At("Choice", 12, choice.Height * 4 / 3 + 8).Y).Drawing?.Name);
        window.Leave();

        var steps = book.History.Steps.Count;
        bool Right(string name, double x, double y)
        {
            var (across, down) = user.At(name, x, y);
            var taken = window.Press(across, down, button: FormMouseButton.Right);
            window.Release(across, down);
            return taken;
        }
        Is("the right button on a control at work is heard", (true, "down2 up2 ", "Go"), (Right("Go", 20, 10), sheet["K1"].ToString(), window.Focus?.Name));
        Is("and is no click", "", sheet["D1"].ToString());
        Is("on a check box it turns nothing", (true, "FALSE"), (Right("Yes", 8, 9), sheet["F1"].ToString() is "" ? "FALSE" : sheet["F1"].ToString()));
        Is("on the control of a form it is the program's, which chooses it", (false, 0), (Right(plain.Drawing.Name, 20, 8), plain.Value));
        window.DesignMode = true;
        Is("and so it is where controls are objects", false, Right("Go", 20, 10));
    }

    /// <summary>In other sizes, on a sheet that is protected, and when the cells change.</summary>
    void Bound()
    {
        using var book = All();
        var sheet = book.Sheets[0];
        foreach (var (zoom, dpi) in ((int, double)[])[(150, 96), (75, 96), (100, 144), (200, 192)])
        {
            var near = new User(sheet, zoom, dpi);
            sheet["J1"] = false;
            near.Click("CheckBox1");
            near.Click("ListBox1", 20, 2 + 3 * 18 + 8);
            Is($"at {zoom} percent and {dpi} to the inch", "TRUE Entry 4", $"{sheet["J1"]} {Value(sheet, "ListBox1")}");
            SheetFormSteps.Control(sheet, "ListBox1").Value = "Entry 1";
        }

        // What a cell says a control shows, and only the next one who changes it writes that into its part.
        var user = new User(sheet);
        var (_, picture) = (user.Window.Paint(), sheet.Drawings.First(d => d.Name == "CheckBox1").Picture!);
        Is("drawn by its picture", "", user.Looks("CheckBox1"));
        sheet["J1"] = false;
        Is("another value of its cell shows", true, user.Looks("CheckBox1").Length > 0);
        Is("without a change of the file", true, picture.AsSpan().SequenceEqual(sheet.Drawings.First(d => d.Name == "CheckBox1").Picture));
        user.Click("CheckBox1");
        Is("and a click goes on from it", ("TRUE", true), (sheet["J1"].ToString(), (bool?)Value(sheet, "CheckBox1")));

        sheet.Protect();
        Refused<InvalidOperationException>("a locked cell", () => user.Click("CheckBox1"));
        Is("keeps its value", ("TRUE", true), (sheet["J1"].ToString(), (bool?)Value(sheet, "CheckBox1")));
        user.Click("ToggleButton1");
        Is("a control without a cell is worked there too", true, (bool?)Value(sheet, "ToggleButton1"));
        sheet.Unprotect();
        SheetFormSteps.Control(sheet, "CheckBox1")["Enabled"] = false;
        Is("one that is not enabled takes the press and does nothing", (true, "TRUE"), (user.Press("CheckBox1", 6, 9), sheet["J1"].ToString()));

        sheet.View = sheet.View with { RightToLeft = true };
        SheetFormSteps.Control(sheet, "CheckBox1")["Enabled"] = true;
        user = new User(sheet);
        user.Click("CheckBox1");
        Is("from right to left", "FALSE", sheet["J1"].ToString());
    }

    /// <summary>Controls that lie in a group with others, whose place is that of the group's own box.</summary>
    void Grouped()
    {
        var workbook = SheetFormSteps.Make();
        var sheet = workbook.Book.Sheets[0];
        foreach (var name in (string[])["Go", "Yes"])
            sheet.Drawings.First(d => d.Name == name).Delete();
        var (go, yes) = (sheet.AddActiveX(VbaControlKind.CommandButton, 6, 6, name: "Go"), sheet.AddActiveX(VbaControlKind.CheckBox, 6, 64, name: "Yes"));
        yes.LinkedCell = "F1";
        var group = sheet.Group(go.Drawing, yes.Drawing);
        group.Left += 90;
        var window = new SheetWindow(sheet, 800, 600);
        void Click(string name)
        {
            var place = window.Bounds(ActiveXControls(sheet).First(d => d.Name == name))!.Value;
            window.Press(place.X + 8, place.Y + 9);
            window.Release(place.X + 8, place.Y + 9);
        }
        Click("Yes");
        Click("Go");
        Is("macros hear those of a group", "TRUE|TRUE|1|Again", $"{sheet["D4"]}|{sheet["F1"]}|{sheet["D1"]}|{ActiveXControls(sheet).First(d => d.Name == "Go").ActiveX!.Caption}");
        Is("which is where it was moved", (96.0, 96.0), (ActiveXControls(sheet).First(d => d.Name == "Go").Left, sheet.Drawings.First(d => d.Kind == DrawingKind.Group).Left));
        using var read = Workbook.Open(workbook.Book.ToArray());
        window = new SheetWindow(sheet = read.Sheets[0], 800, 600);
        Click("Yes");
        Is("without macros they are worked too", "FALSE", sheet["F1"].ToString());
        using var old = Workbook.Open(workbook.Book.ToArray(WorkbookFormat.Excel97));
        window = new SheetWindow(sheet = old.Sheets[0], 800, 600);
        Is("an .xls file has them in the group as well", "Go 96 6 72 24|Yes 96 64 108 18", string.Join('|', sheet.Drawings.First(d => d.Kind == DrawingKind.Group).Members.Select(d => $"{(d.ActiveX == null ? "?" : d.Name)} {d.Left:0} {d.Top:0} {d.Width:0} {d.Height:0}")));
        Click("Yes");
        Is("where they are worked", "FALSE", sheet["F1"].ToString());
    }

    static IEnumerable<SheetDrawing> ActiveXControls(Worksheet sheet) => sheet.Drawings.SelectMany(d => d.Kind == DrawingKind.Group ? d.Members : [d]).Where(d => d.ActiveX != null);

    /// <summary>With macros the sheet's module hears what the window's user does.</summary>
    void Heard()
    {
        var workbook = SheetFormSteps.Make();
        var sheet = workbook.Book.Sheets[0];
        var user = new User(sheet);
        user.Click("Word", 20, 10);
        user.Type("abc");
        Is("typed with macros", ("abc|got", "Word"), ($"{sheet["D2"]}|{sheet["D3"]}", user.Window.Focus?.Name));
        user.Click("Go", 20, 10);
        Is("a button's macro", "lost|1|ABC|Again", $"{sheet["D3"]}|{sheet["D1"]}|{sheet["D2"]}|{SheetFormSteps.Control(sheet, "Go").Caption}");
        Is("its new words show", true, user.Sees().Contains("Again", StringComparison.Ordinal));
        workbook.Book.History.Undo();
        Is("one step with what it did", "|abc|Go", $"{sheet["D1"]}|{sheet["D2"]}|{SheetFormSteps.Control(sheet, "Go").Caption}");
        user.Click("Yes", 8, 9);
        Is("a check box", "TRUE|TRUE", $"{sheet["D4"]}|{sheet["F1"]}");

        sheet["D9"] = "ask";
        user.Click("Go", 20, 10);
        var dialog = workbook.Surroundings.Hands.Windows[^1];
        Is("a macro that asks is waited for", ("Ask", false), (dialog.Name, user.Window.Answering.IsCompleted));
        ShownDialogSteps.Type(dialog, "yes");
        ShownDialogSteps.Key(dialog, 13);
        user.Window.Answering.WaitAsync(TimeSpan.FromSeconds(30)).GetAwaiter().GetResult();
        Is("until it is answered", "yes|asked", $"{sheet["D8"]}|{sheet["D9"]}");

        workbook.Application.EnableMacros(workbook.Book, false);
        sheet["D4"] = "";
        user.Click("Yes", 8, 9);
        Is("without macros it is worked, and nobody hears it", "|FALSE", $"{sheet["D4"]}|{sheet["F1"]}");
    }
}
