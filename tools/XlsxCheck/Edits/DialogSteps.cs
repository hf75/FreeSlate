using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Cells;
using FreeSlate.Xlsx.Editing;

namespace XlsxCheck.Edits;

/// <summary>
/// Dialog sheets: one made and changed, its controls clicked, the sheet copied, all of it undone, saved and read again. And
/// macro sheets, which only files have: how they are shown and what their formulas are.
/// </summary>
sealed class DialogSteps : SmallSteps
{
    public override string Name => "dialogsheets";

    static string Told(Worksheet sheet) => string.Join("; ", sheet.Controls.Select(c => FormattableString.Invariant($"{c.Name} {c.Kind} '{c.Text}' {c.Drawing.Left:0.##},{c.Drawing.Top:0.##} {c.Drawing.Width:0.##}x{c.Drawing.Height:0.##}")));

    public override void Run(string folder)
    {
        var book = Workbook.Create("Data");
        book.Culture = Culture.DeDE;
        var data = book.Sheets[0];
        for (var i = 0; i < 9; i++)
            data[i, 0] = "Entry " + (i + 1);
        book.History.Begin("dialog");
        var sheet = book.AddDialogSheet();
        // As Excel's own (measured): its name, and what stands on it where.
        const string begun = "Dialog 1 Dialog 'Dialogfeldtitel' 68.25,21 262.5x147; Button 2 Button 'OK' 273,42 52.5x15.75; Button 3 Button 'Abbrechen' 273,63 52.5x15.75";
        Is("name of a new dialog sheet", "Dialogfeld1 Dialog False", $"{sheet.Name} {sheet.Kind} {sheet.HasCells}");
        Is("what a new dialog has", begun, Told(sheet));
        Is("the buttons", "True True False, False False True", string.Join(", ", sheet.Controls.Skip(1).Select(c => $"{c.IsDefault} {c.Dismisses} {c.IsCancel}")));
        Is("edges as of plates", true, sheet.Controls.All(c => c.ThreeD));

        book.History.Begin("controls");
        var box = sheet.AddControl(ControlKind.EditBox, 80, 50, 90, 18);
        box.Text = "typed";
        var list = sheet.AddControl(ControlKind.ListBox, 180, 50, 80, 60);
        list.InputRange = "Data!$A$1:$A$9";
        var check = sheet.AddControl(ControlKind.CheckBox, 80, 125, 90, 18);
        check.LinkedCell = "Data!$C$1";
        // Excel puts each on the pixels its places fall into, a list as high as its entries.
        Is("places of controls", "79.5,49.5 90x18; 180,49.5 79.5x61.5; 79.5,124.5 90x18", string.Join("; ", new[] { box, list, check }.Select(c => FormattableString.Invariant($"{c.Drawing.Left:0.##},{c.Drawing.Top:0.##} {c.Drawing.Width:0.##}x{c.Drawing.Height:0.##}"))));
        Is("names of controls", "Edit Box 4, List Box 5, Check Box 6", string.Join(", ", box.Name, list.Name, check.Name));
        Is("text of a check box", "Kontrollkästchen 6", check.Text);
        Is("entries from another sheet", 9, list.Items.Count);
        Refused<InvalidOperationException>("an edit box on a sheet of cells", () => data.AddControl(ControlKind.EditBox, 10, 10, 50, 20));
        Refused<InvalidOperationException>("a cell of a dialog sheet", () => sheet["A1"] = 1);

        box.MultiLine = true;
        box.HasScrollBar = true;
        check.Accelerator = 'K';
        sheet.Controls[1].IsHelp = true;
        Refused<InvalidOperationException>("a list that is a password", () => list.HidesText = true);

        var window = new SheetWindow(sheet, 800, 500);
        var at = window.Bounds(check.Drawing)!.Value;
        var (left, top) = (at.X, at.Y);
        var hit = window.HitTest(left + 10, top + 10);
        Is("the mouse on a check box", ("Check Box 6", ControlPart.Face), (hit.Drawing?.Name, hit.Control));
        Is("the mouse on the grid", WindowPart.None, window.HitTest(5, 5).Part);
        window.Press(left + 10, top + 10);
        window.Release(left + 10, top + 10);
        Is("a click", "On TRUE", $"{check.State} {data["C1"]}");
        Is("what the window shows", true, window.Paint().Items.Count > 0);
        list.Select(3);
        Is("a chosen entry", 3, list.Value);

        book.History.Begin("copy");
        var copy = book.CopySheet(sheet);
        Is("a copied dialog sheet", "Dialogfeld1 (2) Dialog 6", $"{copy.Name} {copy.Kind} {copy.Controls.Count}");
        Is("its controls", Told(sheet), Told(copy));

        book.Save(Path.Combine(folder, "dialogs.xlsx"));
        var again = Workbook.Open(Path.Combine(folder, "dialogs.xlsx"));
        again.Culture = Culture.DeDE;
        var read = again.Sheets[1];
        Is("read again", $"{Told(sheet)} | True True True K 3 On", $"{Told(read)} | {read.Controls[3].MultiLine} {read.Controls[3].HasScrollBar} {read.Controls[1].IsHelp} {read.Controls[5].Accelerator} {read.Controls[4].Value} {read.Controls[5].State}");
        Is("the copy read again", Told(copy), Told(again.Sheets[2]));

        book.History.Undo();
        book.History.Undo();
        Is("controls undone", begun, Told(book.Sheets[1]));
        book.History.Undo();
        Is("the dialog sheet undone", "Data", string.Join(",", book.Sheets.Select(s => s.Name)));
        book.History.Redo();
        book.History.Redo();
        Is("made again", 6, book.Sheets[1].Controls.Count);
        book.DeleteSheet(book.Sheets[1]);
        Is("deleted", 1, book.Sheets.Count);

        // The first option button of each group says so in the file, as Excel writes it.
        book.History.Begin("option buttons");
        var form = book.AddDialogSheet();
        var one = form.AddControl(ControlKind.OptionButton, 80, 50, 90, 18);
        var two = form.AddControl(ControlKind.OptionButton, 80, 70, 90, 18);
        form.AddControl(ControlKind.GroupBox, 180, 45, 80, 60);
        var within = form.AddControl(ControlKind.OptionButton, 185, 60, 60, 18);
        two.LinkedCell = "Data!$D$1";
        two.Click();
        within.Click();
        Is("option buttons of two groups", "Off On On 2", $"{one.State} {two.State} {within.State} {data["D1"]}");
        string Marked()
        {
            using var saved = new MemoryStream();
            book.Save(saved);
            var file = OpcPackage.Open(saved.ToArray());
            var drawing = XDocument.Parse(Encoding.UTF8.GetString(file.ReadBytes(file.PartNames.First(p => p.EndsWith(".vml", StringComparison.Ordinal)))));
            return string.Join(", ", drawing.Descendants().Where(e => e.Name.LocalName == "FirstButton").Select(e => (string?)e.Parent!.Parent!.Attribute("id")));
        }
        Is("the first of each", "_x0000_s1028, _x0000_s1031", Marked());
        var words = Texts(book.Pages(form.Name).SelectMany(p => p.Items)).ToList();
        Is("on paper", true, new[] { "Dialogfeldtitel", "Abbrechen", two.Text }.All(words.Contains));
        one.Drawing.Delete();
        Is("without the first", "_x0000_s1029, _x0000_s1031", Marked());
        book.History.Undo();

        Macros(Path.Combine(folder, "macrosheet.xlsm"));
    }

    void Macros(string path)
    {
        using (var made = Workbook.Create("Data"))
        {
            const string main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var package = made.Package;
            var id = SheetParts.Add(package, "/xl/workbook.xml", "/xl/macrosheets/sheet1.xml", Encoding.UTF8.GetBytes($"<xm:macrosheet xmlns=\"{main}\" xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><sheetViews><sheetView showFormulas=\"1\" workbookViewId=\"0\"/></sheetViews><sheetFormatPr defaultRowHeight=\"15\"/><sheetData><row r=\"1\"><c r=\"A1\"><v>5</v></c></row><row r=\"2\"><c r=\"A2\"><f>A1*2</f><v>8</v></c></row><row r=\"3\"><c r=\"A3\" t=\"b\"><f>RETURN(A1)</f><v>0</v></c></row></sheetData></xm:macrosheet>"),
                "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet", "application/vnd.ms-excel.macrosheet+xml");
            made.Save(path);
            using var file = OpcPackage.Open(File.ReadAllBytes(path));
            var text = Encoding.UTF8.GetString(file.ReadBytes("/xl/workbook.xml"));
            file.Replace("/xl/workbook.xml", Encoding.UTF8.GetBytes(text.Replace("</sheets>", $"<sheet name=\"Macro1\" sheetId=\"9\" r:id=\"{id}\"/></sheets>", StringComparison.Ordinal)));
            using var saved = File.Create(path);
            file.Save(saved);
        }
        using var book = Workbook.Open(path);
        var (data, macros) = (book.Sheets[0], book.Sheets[1]);
        Is("a macro sheet read", "Macro A1:A3 5 =A1*2 =RETURN(A1)", $"{macros.Kind} {macros.UsedRange} {macros["A1"]} {macros.Formula("A2")} {macros.Formula("A3")}");
        data.SetFormula("A1", "=Macro1!A2+1");
        macros["A1"] = 7;
        macros.SetFormula("B2", "=A1*3");
        macros.SetFormula("B3", "=ECHO(FALSE)");
        book.Calculate();
        Is("no calculation of the workbook runs it", "8 FALSE 21 FALSE 9", $"{macros["A2"]} {macros["A3"]} {macros["B2"]} {macros["B3"]} {data["A1"]}");
        // The formulas are shown, the columns twice as wide.
        var window = new SheetWindow(macros, 800, 500);
        var (plain, wide) = (new SheetWindow(data, 800, 500).Bounds(new RangeRef(1, 1, 1, 1))!.Value, window.Bounds(new RangeRef(1, 1, 1, 1))!.Value);
        Is("twice as wide", 2.0, wide.Width / plain.Width);
        Is("formulas shown", "=A1*2,=RETURN(A1)", string.Join(",", Texts(window.Paint().Items).Where(t => t is "=A1*2" or "=RETURN(A1)")));
        book.Save(path);
        using var again = Workbook.Open(path);
        Is("saved and read again", "Macro 7 =A1*3 21", $"{again.Sheets[1].Kind} {again.Sheets[1]["A1"]} {again.Sheets[1].Formula("B2")} {again.Sheets[1]["B2"]}");
    }

    static IEnumerable<string> Texts(IEnumerable<SceneItem> items) => items.SelectMany(i => i is TextItem text ? [text.Text] : i is IHoldsItems within ? Texts(within.Items) : []);
}
