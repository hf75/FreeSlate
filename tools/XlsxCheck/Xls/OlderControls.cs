using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using XlsxCheck.Excel;

namespace XlsxCheck.Xls;

/// <summary>
/// Workbooks with every control of a form Excel has, each in several states, as Excel makes them itself: what the older
/// formats tell of them (see <see cref="OlderTruth.SaveAll"/>) is held against them. Workbooks with controls are few among
/// the projects' files. Each kind has a workbook of its own, for Excel ends over some when it saves them in the older formats.
/// </summary>
[SupportedOSPlatform("windows")]
public static class OlderControls
{
    // XlFormControl
    const int Button = 0, CheckBox = 1, DropDown = 2, GroupBox = 4, Label = 5, ListBox = 6, OptionButton = 7, ScrollBar = 8, Spinner = 9;

    /// <summary>Has Excel make the workbooks own~control-KIND.xlsx in a folder.</summary>
    public static int Make(string folder)
    {
        Directory.CreateDirectory(folder);
        var kinds = new (string Name, Action<Sheet> Fill)[]
        {
            ("button", Buttons), ("check", CheckBoxes), ("option", OptionButtons), ("label", Labels), ("list", ListBoxes), ("drop", DropDowns), ("bar", Bars), ("text", Texts),
        };
        return OlderTruth.InTurn(session =>
        {
            session ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(3) };
            foreach (var (name, fill) in kinds)
            {
                var path = Path.GetFullPath(Path.Combine(folder, "own~control-" + name + ".xlsx"));
                session.Step(() =>
                {
                    // xlWBATWorksheet
                    object book = session.Application.Workbooks.Add(-4167);
                    try
                    {
                        dynamic sheet = ((dynamic)book).Worksheets[1];
                        sheet.Name = "Controls";
                        for (var row = 1; row <= 12; row++)
                            sheet.Cells[row, 1].Value2 = "Item " + row;
                        fill(new Sheet(sheet));
                        File.Delete(path);
                        ExcelSession.Call(book, "SaveAs", [("Filename", path), ("FileFormat", 51)]);
                    }
                    finally
                    {
                        ExcelSession.Close(book);
                    }
                    return 0;
                });
                Console.WriteLine("  " + name);
            }
            return session;
        }) ? 0 : 1;
    }

    /// <summary>The sheet the controls are put on, one beside the other.</summary>
    sealed class Sheet(dynamic sheet)
    {
        int made;

        public dynamic Add(int kind, double width = 90, double height = 24)
        {
            var (column, row) = (made % 5, made / 5);
            made++;
            return sheet.Shapes.AddFormControl(kind, 80 + column * 110, 10 + row * 60, width, height);
        }

        public dynamic Text() => sheet.Shapes.AddTextbox(1, 80 + made++ * 110, 10, 90, 40);
    }

    static void Say(string what, Action work)
    {
        try { work(); } catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { Console.WriteLine($"  {what}: {e.Message}"); }
    }

    static void Buttons(Sheet sheet)
    {
        var button = sheet.Add(Button);
        Say("button", () => { button.DrawingObject.Caption = "Press"; button.OnAction = "Go"; });
        var plain = sheet.Add(Button);
        Say("button 2", () => { plain.DrawingObject.Font.Bold = true; plain.DrawingObject.HorizontalAlignment = -4131; plain.DrawingObject.PrintObject = true; });
    }

    static void CheckBoxes(Sheet sheet)
    {
        foreach (var value in (int[])[-4146, 1, 2])
        {
            var box = sheet.Add(CheckBox);
            Say("check box " + value, () => { box.ControlFormat.Value = value; box.DrawingObject.Caption = "Check " + value; });
            if (value == 1)
                Say("check box's cell", () => { box.ControlFormat.LinkedCell = "$C$3"; box.OnAction = "Go"; });
            if (value == 2)
                Say("flat check box", () => { box.DrawingObject.Display3DShading = false; box.DrawingObject.Locked = false; });
        }
        var colored = sheet.Add(CheckBox);
        Say("colored check box", () => { colored.Fill.ForeColor.SchemeColor = 13; colored.Fill.Visible = -1; colored.Line.ForeColor.SchemeColor = 10; colored.Line.Visible = -1; });
    }

    static void OptionButtons(Sheet sheet)
    {
        var group = sheet.Add(GroupBox, 200, 54);
        Say("group box", () => group.DrawingObject.Caption = "Group");
        for (var i = 0; i < 3; i++)
        {
            var option = sheet.Add(OptionButton);
            var number = i;
            Say("option button " + i, () =>
            {
                option.DrawingObject.Caption = "Option " + number;
                if (number == 1)
                {
                    option.ControlFormat.Value = 1;
                    option.ControlFormat.LinkedCell = "$C$4";
                }
            });
        }
        var flat = sheet.Add(GroupBox, 90, 54);
        Say("flat group box", () => flat.DrawingObject.Display3DShading = false);
    }

    static void Labels(Sheet sheet)
    {
        var label = sheet.Add(Label);
        Say("label", () => label.DrawingObject.Caption = "A label");
        var second = sheet.Add(Label);
        Say("label 2", () => second.OnAction = "Go");
    }

    static void ListBoxes(Sheet sheet)
    {
        var list = sheet.Add(ListBox, 90, 54);
        Say("list box", () => { list.ControlFormat.ListFillRange = "$A$1:$A$12"; list.ControlFormat.LinkedCell = "$C$5"; list.ControlFormat.Value = 3; });
        var several = sheet.Add(ListBox, 90, 54);
        Say("list box of several", () => { several.ControlFormat.ListFillRange = "$A$1:$A$5"; several.DrawingObject.MultiSelect = 4; several.DrawingObject.Selected = new object[] { true, false, true, false, false }; });
        var extended = sheet.Add(ListBox, 90, 54);
        Say("list box, extended", () => { extended.ControlFormat.ListFillRange = "$A$1:$A$4"; extended.DrawingObject.MultiSelect = -4154; extended.DrawingObject.Display3DShading = false; });
        sheet.Add(ListBox, 90, 54);
    }

    static void DropDowns(Sheet sheet)
    {
        var drop = sheet.Add(DropDown);
        Say("drop-down", () => { drop.ControlFormat.ListFillRange = "$A$1:$A$12"; drop.ControlFormat.LinkedCell = "$C$6"; drop.ControlFormat.DropDownLines = 5; drop.ControlFormat.Value = 2; });
        var dark = sheet.Add(DropDown);
        Say("drop-down 2", () => dark.DrawingObject.Display3DShading = false);
    }

    static void Bars(Sheet sheet)
    {
        var scroll = sheet.Add(ScrollBar, 90, 16);
        Say("scroll bar", () => { scroll.ControlFormat.Min = 5; scroll.ControlFormat.Max = 50; scroll.ControlFormat.SmallChange = 2; scroll.ControlFormat.LargeChange = 7; scroll.ControlFormat.Value = 21; scroll.ControlFormat.LinkedCell = "$C$7"; });
        var upright = sheet.Add(ScrollBar, 16, 54);
        Say("scroll bar 2", () => upright.DrawingObject.Display3DShading = false);
        var spinner = sheet.Add(Spinner, 16, 30);
        Say("spinner", () => { spinner.ControlFormat.Min = 1; spinner.ControlFormat.Max = 9; spinner.ControlFormat.Value = 4; spinner.ControlFormat.LinkedCell = "$C$8"; spinner.OnAction = "Go"; });
    }

    /// <summary>A text box whose words come from a cell, and one whose words are its own.</summary>
    static void Texts(Sheet sheet)
    {
        var text = sheet.Text();
        Say("text of a cell", () => { text.DrawingObject.Formula = "=$A$2"; text.OnAction = "Go"; });
        var free = sheet.Text();
        Say("text", () => { free.DrawingObject.Caption = "Its own"; free.DrawingObject.AutoSize = true; });
    }
}
