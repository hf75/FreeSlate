using System.IO.Compression;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Xlsx;

namespace XlsxCheck.Vba;

/// <summary>
/// Dialogs of macros without Excel: begun, filled with every kind of control, their properties, the order of the Tab key, pages and tabs, undone, exported
/// and imported, damaged. What Excel makes of such dialogs was measured (<see cref="MacroTruthCommand"/>).
/// </summary>
public sealed class DialogSteps : SmallSteps
{
    public override string Name => "dialogs";

    static readonly VbaControlKind[] Kinds = [.. Enum.GetValues<VbaControlKind>().Where(k => k is not (VbaControlKind.Form or VbaControlKind.Page or VbaControlKind.Other))];

    public override void Run(string folder)
    {
        foreach (var steps in new[] { Begun, Named, Valued, Ordered, Paged, Drawn, Undone, () => Exported(folder), Damaged, Alone })
        {
            try
            {
                steps();
            }
            catch (Exception e)
            {
                Is("the steps go through", "", e.ToString());
            }
        }
    }

    static Workbook Saved(Workbook book) => Workbook.Open(book.ToArray());

    static (Workbook Book, VbaForm Form) New(string name = "UserForm1")
    {
        var book = Workbook.Create();
        return (book, book.AddMacros().Add(VbaModuleKind.Form, name).Form!);
    }

    static string Names(VbaControl holder) => string.Join(" ", holder.Controls.Select(c => c.Name));

    void Begun()
    {
        var (book, form) = New();
        using var held = book;
        Is("a new dialog", ("UserForm1", "UserForm1", 235.5, 156.0, 1), (form.Name, form.Caption, form.Width, form.Height, (int)form["StartUpPosition"]!));
        Is("it refers to the library of dialogs", true, book.Macros!.References.Any(r => r.Name == "MSForms"));
        Is("other modules have none", null, book.Module!.Form);
        foreach (var kind in Kinds)
        {
            var control = form.Add(kind);
            Is($"a new {kind}", ($"{kind}1", form.Controls.Count - 1, true, true), (control.Name, control.TabIndex, control.Visible, control.Enabled));
        }
        form.Find("frame1")!.Add(VbaControlKind.TextBox).Value = "inside";
        Is("numbered over the whole dialog", "TextBox2", Names(form.Find("Frame1")!));
        Is("a multipage begins with two pages", "Page1 Page2", Names(form.Find("MultiPage1")!));
        Is("a tab strip with two tabs", "Tab1 Tab2", string.Join(" ", form.Find("TabStrip1")!.Tabs.Select(t => t.Caption)));
        Is("nobody has the number of another", form.All.Count() + 1, form.All.Select(c => c.Site!.Number("ID")).Append(form.Find("MultiPage1")!.StripSite!.Number("ID")).Distinct().Count());

        using var again = Saved(book);
        var read = again.Macros!["UserForm1"]!.Form!;
        Is("saved and read", ProjectText(form), ProjectText(read));
        Is("looking changes nothing", false, again.Macros.IsChanged);
        Is("what holds a control", ("Frame1", "UserForm1", "UserForm1"), (read.Find("TextBox2")!.Parent!.Name, read.Find("TextBox2")!.Form!.Name, read.Find("Frame1")!.Parent!.Name));
        Is("the bytes stay", true, again.ReadPart("/xl/vbaProject.bin")!.AsSpan().SequenceEqual(Workbook.Open(again.ToArray()).ReadPart("/xl/vbaProject.bin")));

        // A dialog in a document or a deck is the same.
        Is("a project alone", ProjectText(form), ProjectText(VbaProject.Read(book.Macros!.ToArray())["UserForm1"]!.Form!));
    }

    static string ProjectText(VbaForm form) => VbaFilesCommand.Describe(form);

    void Named()
    {
        var (book, form) = New();
        using var held = book;
        var button = form.Add(VbaControlKind.CommandButton, "OK");
        Is("named", ("OK", "OK"), (button.Name, button.Caption));
        button.Name = "Cancel_1";
        Is("renamed, the caption stays", ("Cancel_1", "OK"), (button.Name, button.Caption));
        var frame = form.Add(VbaControlKind.Frame);
        Refused<InvalidOperationException>("a name twice", () => frame.Add(VbaControlKind.Label, "cancel_1"));
        foreach (var name in new[] { "", "1a", "a b", "a-b", "Next", "_a" })
            Refused<InvalidOperationException>($"the name '{name}'", () => button.Name = name);
        button.Name = "\u00C4rger";
        form.Name = "Settings";
        Is("the dialog and its module", ("Settings", "Settings"), (form.Module.Name, form.Name));
        using var again = Saved(book);
        Is("saved", ("Settings", "\u00C4rger Frame1"), (again.Macros!["Settings"]!.Form!.Name, Names(again.Macros["Settings"]!.Form!)));
        Is("its caption stays", "UserForm1", again.Macros["Settings"]!.Form!.Caption);
        Refused<InvalidOperationException>("a page in a dialog", () => form.Add(VbaControlKind.Page));
        Refused<InvalidOperationException>("a dialog in a dialog", () => form.Add(VbaControlKind.Form));
        Refused<InvalidOperationException>("a control in a button", () => button.Add(VbaControlKind.Label));
        Refused<InvalidOperationException>("a button in a multipage", () => form.Add(VbaControlKind.MultiPage).Add(VbaControlKind.CommandButton));
    }

    void Valued()
    {
        var (book, form) = New();
        using var held = book;
        var text = form.Add(VbaControlKind.TextBox);
        (text.Left, text.Top, text.Width, text.Height, text.Value, text["MultiLine"], text["TextAlign"], text["ControlSource"]) = (12, 18, 90, 36, "one\r\ntwo", true, 2, "Sheet1!A1");
        text.Font = text.Font! with { Bold = true, Size = 10 };
        text["backcolor"] = 0x00C0FFFF;
        text["ForeColor"] = 0x80000011L;
        var box = form.Add(VbaControlKind.CheckBox);
        box.Value = true;
        var third = form.Add(VbaControlKind.CheckBox);
        (third["TripleState"], third.Value) = (true, null);
        var bar = form.Add(VbaControlKind.ScrollBar);
        (bar["Min"], bar["Max"], bar.Value) = (10, 20, 15);
        var list = form.Add(VbaControlKind.ListBox);
        (list["ColumnCount"], list["ColumnWidths"], list["RowSource"], list["MultiSelect"]) = (3, "20 pt;;1 in", "A1:C4", 2);
        form["ShowModal"] = false;
        form["Tag"] = "say \"when\"";
        form.Caption = "Pr\u00E4gung";
        using var again = Saved(book);
        var read = again.Macros!["UserForm1"]!.Form!;
        var had = read.Find("TextBox1")!;
        Is("its place", (12.0, 18.0, 90.0, 36.0), (Math.Round(had.Left, 1), Math.Round(had.Top, 1), Math.Round(had.Width, 1), Math.Round(had.Height, 1)));
        Is("its text and how it stands", ("one\r\ntwo", true, 2, "Sheet1!A1"), (had.Value, had["MultiLine"], had["TextAlign"], had["ControlSource"]));
        Is("its font", ("Tahoma", 10.0, true, 700), (had.Font!.Name, had.Font.Size, had["FontBold"], had.Font.Weight));
        Is("its colors", (0x00C0FFFF, unchecked((int)0x80000011)), (had["BackColor"], had["ForeColor"]));
        Is("checked, and neither", (true, null), (read.Find("CheckBox1")!.Value, read.Find("CheckBox2")!.Value));
        Is("a bar", (10, 20, 15), (read.Find("ScrollBar1")!["Min"], read.Find("ScrollBar1")!["Max"], read.Find("ScrollBar1")!.Value));
        Is("the columns of a list", (3, "20 pt;;72 pt", "A1:C4", 2), (read.Find("ListBox1")!["ColumnCount"], read.Find("ListBox1")!["ColumnWidths"], read.Find("ListBox1")!["RowSource"], read.Find("ListBox1")!["MultiSelect"]));
        Is("the window", (false, "say \"when\"", "Pr\u00E4gung"), (read["ShowModal"], read["Tag"], read.Caption));

        Refused<InvalidOperationException>("a property it has not", () => text["Picture"] = null);
        Refused<InvalidOperationException>("a property nobody has", () => _ = text["Colour"]);
        Refused<InvalidOperationException>("a number no choice has", () => text["TextAlign"] = 4);
        Refused<InvalidOperationException>("a value outside its bounds", () => bar.Value = 21);
        Refused<InvalidOperationException>("a text where a number is", () => bar["Min"] = "many");
        Refused<InvalidOperationException>("a size less than nothing", () => text.Width = -1);
        Refused<InvalidOperationException>("a width of a column that is none", () => list["ColumnWidths"] = "wide");
        Is("refused, all stays", (2, 15, 10, 90.0, "20 pt;;72 pt"), (text["TextAlign"], bar.Value, bar["Min"], Math.Round(text.Width, 1), list["ColumnWidths"]));

        // Of all buttons one is the one Enter presses, and one that of Esc.
        var (one, two) = (form.Add(VbaControlKind.CommandButton), form.Add(VbaControlKind.Frame).Add(VbaControlKind.CommandButton));
        one["Default"] = true;
        two["Default"] = true;
        two["Cancel"] = true;
        Is("one default button", (false, true, true), (one["Default"], two["Default"], two["Cancel"]));
    }

    void Ordered()
    {
        var (book, form) = New();
        using var held = book;
        var labels = Enumerable.Range(0, 5).Select(_ => form.Add(VbaControlKind.Label)).ToList();
        string Tabs() => string.Join(" ", form.Controls.Select(c => c.TabIndex));
        labels[4].TabIndex = 0;
        Is("the last one first", "1 2 3 4 0", Tabs());
        labels[4].TabIndex = 99;
        Is("behind all of them", "0 1 2 3 4", Tabs());
        form.Remove(labels[1]);
        Is("one taken out", ("0 1 2 3", "Label1 Label3 Label4 Label5"), (Tabs(), Names(form)));
        Is("it has no place any more", null, labels[1].Parent);
        form.Move(labels[4], 0);
        Is("behind the others", ("3 0 1 2", "Label5 Label1 Label3 Label4"), (Tabs(), Names(form)));
        Refused<InvalidOperationException>("taken out twice", () => form.Remove(labels[1]));
        Is("its name is free again", "Label2", form.Add(VbaControlKind.Label).Name);
        var read = VbaProject.Read(book.Macros!.ToArray())["UserForm1"]!.Form!;
        Is("saved in this order", (Tabs(), Names(form)), (string.Join(" ", read.Controls.Select(c => c.TabIndex)), Names(read)));
    }

    void Paged()
    {
        var (book, form) = New();
        using var held = book;
        var pages = form.Add(VbaControlKind.MultiPage);
        pages.Controls[0].Caption = "&First";
        pages.Controls[1].Add(VbaControlKind.TextBox).Value = "on the second";
        var third = pages.Add(VbaControlKind.Page, "Third");
        (third.Caption, third["ControlTipText"], third.Enabled) = ("The third", "the last one", false);
        pages.Move(third, 0);
        Is("a page moved", ("Third Page1 Page2", "The third|&First|Page2"), (Names(pages), string.Join("|", pages.Tabs.Select(t => t.Caption))));
        pages.Value = 2;
        using (var again = Saved(book))
        {
            var read = again.Macros!["UserForm1"]!.Form!.Find("MultiPage1")!;
            Is("saved", (Names(pages), "The third|&First|Page2", 2), (Names(read), string.Join("|", read.Controls.Select(c => c.Caption)), read.Value));
            Is("the page's own", ("the last one", false), (read.Controls[0]["ControlTipText"], read.Controls[0].Enabled));
            Is("what stands on a page", "on the second", read.Controls[2].Controls[0].Value);
        }
        pages.Remove(pages.Controls[2]);
        Is("the page in front taken out", ("Third Page1", 1, 2), (Names(pages), pages.Value, pages.Tabs.Count));
        Is("the text on it is gone", null, form.Find("TextBox1"));

        var strip = form.Add(VbaControlKind.TabStrip);
        var tab = strip.AddTab("More");
        (tab.ControlTipText, tab.Accelerator, tab.Tag) = ("and more", "M", "3");
        strip.Value = 2;
        strip.RemoveTab(strip.Tabs[0]);
        Is("a tab taken out before the one in front", ("Tab2 More", 1), (string.Join(" ", strip.Tabs.Select(t => t.Caption)), strip.Value));
        Refused<InvalidOperationException>("a tab of another", () => strip.RemoveTab(pages.Tabs[0]));
        Refused<InvalidOperationException>("a tab for a label", () => form.Add(VbaControlKind.Label).AddTab());
        var had = VbaProject.Read(book.Macros!.ToArray())["UserForm1"]!.Form!.Find("TabStrip1")!;
        Is("the tabs saved", ("Tab2 More", "and more", "M", "3"), (string.Join(" ", had.Tabs.Select(t => t.Caption)), had.Tabs[1].ControlTipText, had.Tabs[1].Accelerator, had.Tabs[1].Tag));

        VbaControl holder = form;
        Refused<InvalidOperationException>("frames without an end", () =>
        {
            for (var i = 0; i < 1000; i++)
                holder = holder.Add(VbaControlKind.Frame);
        });
        Is("as deep as it goes can be read", form.All.Count(), VbaProject.Read(book.Macros!.ToArray())["UserForm1"]!.Form!.All.Count());
    }

    /// <summary>Pictures are the bytes of their files.</summary>
    void Drawn()
    {
        var (book, form) = New();
        using var held = book;
        byte[] dot = [0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 1, 0, 1, 0, 0x80, 0, 0, 0xFF, 0, 0, 0, 0, 0, 0x2C, 0, 0, 0, 0, 1, 0, 1, 0, 0, 2, 2, 0x44, 1, 0, 0x3B];
        foreach (var kind in new[] { VbaControlKind.Image, VbaControlKind.CommandButton, VbaControlKind.Label, VbaControlKind.Frame, VbaControlKind.CheckBox })
            form.Add(kind)["Picture"] = dot;
        form["Picture"] = dot;
        form.Controls[0]["PictureSizeMode"] = 3;
        form.Controls[1]["PicturePosition"] = 1;
        form.Controls[2]["Picture"] = null;
        var read = VbaProject.Read(book.Macros!.ToArray())["UserForm1"]!.Form!;
        Is("the picture of an image", true, dot.AsSpan().SequenceEqual((byte[]?)read.Controls[0]["Picture"]));
        Is("of a button", true, dot.AsSpan().SequenceEqual((byte[]?)read.Controls[1]["Picture"]));
        Is("of the dialog", true, dot.AsSpan().SequenceEqual((byte[]?)read["Picture"]));
        Is("one taken away", null, read.Controls[2]["Picture"]);
        Is("how they stand", (3, 1), (read.Controls[0]["PictureSizeMode"], read.Controls[1]["PicturePosition"]));
    }

    void Undone()
    {
        using var made = New().Book;
        made.Macros!["UserForm1"]!.Form!.Add(VbaControlKind.Label).Caption = "first";
        using var book = Saved(made);
        VbaForm Now() => book.Macros!["UserForm1"]!.Form!;
        book.History.Begin("look");
        _ = Now().Controls[0].Caption;
        Is("looking is no step", false, book.History.CanUndo);
        book.History.Begin("caption");
        Now().Controls[0].Caption = "second";
        book.History.Begin("button");
        Now().Add(VbaControlKind.CommandButton);
        Is("both done", ("Label1 CommandButton1", "second"), (Names(Now()), Now().Controls[0].Caption));
        book.History.Undo();
        Is("the button undone", ("Label1", "second"), (Names(Now()), Now().Controls[0].Caption));
        book.History.Undo();
        Is("the caption undone", ("first", false), (Now().Controls[0].Caption, book.Macros!.IsChanged));
        book.History.Redo();
        book.History.Redo();
        Is("done again", ("Label1 CommandButton1", "second"), (Names(Now()), Now().Controls[0].Caption));
        book.History.Begin("module");
        book.Macros.Remove(Now().Module);
        Is("the dialog taken out", null, book.Macros["UserForm1"]);
        book.History.Undo();
        Is("back again", "Label1 CommandButton1", Names(Now()));
    }

    void Exported(string folder)
    {
        var (book, form) = New("Ask");
        using var held = book;
        form.Module.Code = "Private Sub OK_Click()\r\n    Unload Me\r\nEnd Sub\r\n";
        form.Add(VbaControlKind.CommandButton, "OK").Caption = "Fine";
        form.Add(VbaControlKind.MultiPage).Controls[1].Add(VbaControlKind.CheckBox).Value = true;
        var path = Path.Combine(folder, "Ask.frm");
        form.Module.Export(path);
        Is("two files", (true, true), (File.Exists(path), File.Exists(Path.Combine(folder, "Ask.frx"))));
        Is("the first is a text", true, File.ReadAllText(path).StartsWith("VERSION 5.00\r\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Ask \r\n   Caption         =   \"Ask\"\r\n", StringComparison.Ordinal));
        var made = book.Macros!.Import(path);
        Is("imported beside the first", ("Ask1", form.Module.Code), (made.Name, made.Code));
        Is("with its controls", ProjectText(form).Replace("Name=Ask|", "", StringComparison.Ordinal), ProjectText(made.Form!).Replace("Name=Ask1|", "", StringComparison.Ordinal));
        Refused<InvalidDataException>("without its second file", () => book.Macros.Import(form.Module.Export() with { Binary = null }));
        using var again = Saved(book);
        Is("both saved", "Ask Ask1", string.Join(" ", again.Macros!.Modules.Where(m => m.Form != null).Select(m => m.Name)));
    }

    /// <summary>A dialog that cannot be read is told as damaged, and saved as it is; the rest of the project goes on.</summary>
    void Damaged()
    {
        var (book, form) = New();
        using var held = book;
        form.Add(VbaControlKind.Frame).Add(VbaControlKind.Label);
        form.Add(VbaControlKind.ListBox);
        var good = CompoundStorage.Read(book.Macros!.ToArray());
        foreach (var (what, damage) in new (string, Action<CompoundStorage>)[]
                 {
                     ("without its form", s => s.Remove("f")), ("the form cut short", s => s.Set("f", s.Stream("f")![..^9])), ("without its controls", s => s.Set("o", [])),
                     ("more controls than bytes", s => s.Set("f", [.. s.Stream("f")!.Select((b, i) => i is >= 38 and < 42 ? (byte)0x7F : b)])), ("without the storage of a frame", s => s.Remove("i01")),
                 })
        {
            var root = good.As(CompoundStorage.RootName);
            var dialog = good.Storage("UserForm1")!.As("UserForm1");
            damage(dialog);
            root.Remove("UserForm1");
            root.Add(dialog);
            var project = VbaProject.Read(root.ToArray());
            Refused<InvalidDataException>(what, () => _ = project["UserForm1"]!.Form);
            project.Add(VbaModuleKind.Standard, "Module1");
            var again = CompoundStorage.Read(project.ToArray());
            Is($"{what}: saved as it is", true, again.Storage("UserForm1")!.Same(dialog));
        }
    }

    /// <summary>Controls that stand on a sheet, a page or a slide: each kind in each way Office keeps it, with every property as in a dialog.</summary>
    void Alone()
    {
        XNamespace ax = "http://schemas.microsoft.com/office/2006/activeX", links = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var (book, form) = New();
        using var held = book;
        foreach (var (kind, id) in VbaControl.FormsClasses)
        {
            var model = form.Add(kind);
            if (model.HasProperty("Caption"))
                model.Caption = "Größe; 100 % & \u0416";
            if (model.Font != null)
                model.Font = new VbaControlFont("Cambria", 11) { Bold = true, Italic = true };
            if (model.HasProperty("Picture"))
                model["Picture"] = new byte[] { 0x42, 0x4D, 1, 2, 3 };
            model["BackColor"] = 0x00336699;
            model.Enabled = false;
            foreach (var (name, value) in new (string, object)[] { ("Value", kind is VbaControlKind.ScrollBar or VbaControlKind.SpinButton ? 7 : kind == VbaControlKind.TabStrip ? 1 : "true"), ("ColumnWidths", "20 pt;;30 pt"), ("ColumnCount", 3),
                         ("Accelerator", "9"), ("PasswordChar", "*"), ("TakeFocusOnClick", false), ("GroupName", "Group 1"), ("PictureTiling", true), ("AutoSize", true), ("TripleState", true), ("Style", kind == VbaControlKind.ComboBox ? 2 : 1) })
            {
                if (model.HasProperty(name) && !(name == "Value" && kind is VbaControlKind.ListBox or VbaControlKind.MultiPage))
                    model[name] = value is "true" && kind != VbaControlKind.TextBox && kind != VbaControlKind.ComboBox ? true : value;
            }
            if (kind == VbaControlKind.TabStrip)
            {
                (model.Tabs[0].Caption, model.Tabs[0].ControlTipText, model.Tabs[1].Enabled, model.Tabs[1].Accelerator) = ("First", "the first", false, "S");
                model.AddTab("Third").Visible = false;
            }
            if (kind == VbaControlKind.Frame)
                model.Add(VbaControlKind.CheckBox).Value = true;
            var holds = kind is VbaControlKind.Frame or VbaControlKind.MultiPage;
            foreach (var how in holds ? ["persistStorage"] : new[] { "persistStream", "persistStreamInit", "persistStorage", "persistPropertyBag" })
            {
                var root = new XElement(ax + "ocx", new XAttribute(ax + "classid", id.ToString("B").ToUpperInvariant()), new XAttribute(ax + "persistence", how));
                if (how != "persistPropertyBag")
                    root.Add(new XAttribute(links + "id", "rId1"));
                var stored = new CompoundStorage(CompoundStorage.RootName) { ClassId = id };
                stored.Set("contents", holds ? [] : new VbaControl(kind, null).WriteOwn());
                var parts = new Dictionary<string, byte[]>
                {
                    ["rId1"] = holds ? model.WriteHolder(CompoundStorage.RootName).ToArray() : how == "persistStorage" ? stored.ToArray() : [.. id.ToByteArray(), .. new VbaControl(kind, null).WriteOwn()],
                };
                var control = VbaControl.FromPart(root, parts.GetValueOrDefault);
                foreach (var tab in kind == VbaControlKind.TabStrip ? model.Tabs : [])
                {
                    var made = control.AddTab(tab.Caption);
                    (made.ControlTipText, made.Tag, made.Accelerator, made.Visible, made.Enabled) = (tab.ControlTipText, tab.Tag, tab.Accelerator, tab.Visible, tab.Enabled);
                }
                foreach (var name in holds ? [] : control.PropertyNames)
                    control[name] = model[name];
                var written = control.ToPart(root, parts.GetValueOrDefault, picture =>
                {
                    var link = "rId" + (parts.Count + 1);
                    parts[link] = picture;
                    return link;
                });
                if (written != null)
                    parts["rId1"] = written;
                var again = VbaControl.FromPart(XElement.Parse(root.ToString(SaveOptions.DisableFormatting)), parts.GetValueOrDefault);
                Is($"a {kind} kept by {how}", VbaFilesCommand.Describe(control), VbaFilesCommand.Describe(again));
                Is($"a {kind} kept by {how} is the one of the dialog", "", string.Join(' ', again.PropertyNames.Where(n => !Equals(again[n], model[n]) && !(again[n] is byte[] a && model[n] is byte[] b && a.AsSpan().SequenceEqual(b)))));
                Is($"a {kind} kept by {how} has its class", id, again.ClassId);
            }
        }
        var root2 = new XElement(ax + "ocx", new XAttribute(ax + "classid", "{8BD21D40-EC42-11CE-9E0D-00AA006002F3}"), new XAttribute(ax + "persistence", "persistPropertyBag"),
            new XElement(ax + "ocxPr", new XAttribute(ax + "name", "Caption"), new XAttribute(ax + "value", "Yes")), new XElement(ax + "ocxPr", new XAttribute(ax + "name", "Unknown"), new XAttribute(ax + "value", "kept")));
        var box = VbaControl.FromPart(root2, _ => null);
        Is("what a sheet says of its controls is not theirs", (false, false, false, true), (box.HasProperty("Name"), box.HasProperty("Tag"), box.HasProperty("Visible"), box.HasProperty("Caption")));
        Refused<InvalidOperationException>("its name", () => box.Name = "Other");
        Refused<InvalidOperationException>("its place", () => box.Left = 10);
        box.Caption = "No";
        box.Value = true;
        Is("a list of properties has no second part", null, box.ToPart(root2, _ => null, _ => ""));
        Is("what is unknown stays, what is new stands in the order of the structure", "Value=1 Caption=No Unknown=kept", string.Join(' ', root2.Elements().Select(e => $"{(string?)e.Attribute(ax + "name")}={(string?)e.Attribute(ax + "value")}")));
        box.Caption = "";
        box.ToPart(root2, _ => null, _ => "");
        Is("what is usual is not told", "Value=1 Unknown=kept", string.Join(' ', root2.Elements().Select(e => $"{(string?)e.Attribute(ax + "name")}={(string?)e.Attribute(ax + "value")}")));
        Refused<InvalidDataException>("another class in the second part", () => VbaControl.FromPart(new XElement(ax + "ocx", new XAttribute(ax + "classid", "{8BD21D40-EC42-11CE-9E0D-00AA006002F3}"), new XAttribute(ax + "persistence", "persistStream"), new XAttribute(links + "id", "rId1")), _ => new byte[40]));
        Is("one of another library", VbaControlKind.Other, VbaControl.FromPart(new XElement(ax + "ocx", new XAttribute(ax + "classid", "{D27CDB6E-AE6D-11CF-96B8-444553540000}"), new XAttribute(ax + "persistence", "persistPropertyBag")), _ => null).Kind);
    }
}
