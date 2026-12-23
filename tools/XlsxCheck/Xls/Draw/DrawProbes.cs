using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using XlsxCheck.Excel;

namespace XlsxCheck.Xls.Draw;

/// <summary>
/// Workbooks Excel makes with one object of every kind in many settings, whose .xls the engine's are held against: form
/// controls, and what else a drawing holds that is hard to write by hand. They land in artifacts/xlsdraw/probes.
/// </summary>
[SupportedOSPlatform("windows")]
static partial class DrawProbes
{
    static readonly Dictionary<string, Action<dynamic, dynamic>> All = new(StringComparer.OrdinalIgnoreCase)
    {
        ["form-kinds"] = FormKinds, ["form-lists"] = FormLists, ["form-groups"] = FormGroups, ["form-numbers"] = FormNumbers, ["form-dialog"] = FormDialog, ["activex"] = ActiveX,
    };

    /// <summary>Makes the probes whose names have one of the words.</summary>
    public static int Run(List<string> words)
    {
        var failed = 0;
        var chosen = All.Where(p => words.Count == 0 || words.Any(w => p.Key.Contains(w, StringComparison.OrdinalIgnoreCase))).ToList();
        for (var next = 0; next < chosen.Count;)
        {
            using var turn = new ExcelTurn();
            if (!turn.WaitOne(TimeSpan.FromMinutes(40)))
                return 1;
            var held = System.Diagnostics.Stopwatch.StartNew();
            ExcelSession? excel = null;
            try
            {
                for (; next < chosen.Count && held.Elapsed < TimeSpan.FromSeconds(150); next++)
                {
                    var (name, make) = (chosen[next].Key, chosen[next].Value);
                    var to = Path.Combine(DrawTruth.Folder, "probes", name + ".xlsx");
                    Directory.CreateDirectory(Path.GetDirectoryName(to)!);
                    File.Delete(to);
                    try
                    {
                        excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(2) };
                        var session = excel;
                        session.Step(() =>
                        {
                            dynamic book = session.Application.Workbooks.Add();
                            try
                            {
                                make(session.Application, book);
                                ExcelSession.Call((object)book, "SaveAs", [("Filename", Path.GetFullPath(to)), ("FileFormat", 51)]);
                            }
                            finally
                            {
                                ExcelSession.Close(book);
                            }
                            return 0;
                        });
                        Console.WriteLine($"  {name} made");
                    }
                    catch (Exception e) when (e is COMException or IOException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or UnauthorizedAccessException or System.Reflection.TargetInvocationException)
                    {
                        failed++;
                        Console.WriteLine($"  {name}: {(e.InnerException ?? e).Message} {e.StackTrace?.Split('\n').FirstOrDefault(l => l.Contains("DrawProbes", StringComparison.Ordinal))?.Trim()}");
                        if (excel is { Broken: true })
                            excel = null;
                    }
                }
            }
            finally
            {
                excel?.Dispose();
                turn.Release();
            }
        }
        return failed;
    }

    /// <summary>Does what Excel may refuse, and says so.</summary>
    static void Try(string what, Action work)
    {
        try
        {
            work();
        }
        catch (Exception e) when (e is COMException or Microsoft.CSharp.RuntimeBinder.RuntimeBinderException or InvalidCastException or ArgumentException or NotImplementedException or System.Reflection.TargetInvocationException)
        {
            Console.WriteLine($"    {what}: {(e.InnerException ?? e).Message}");
        }
    }

    const int Button = 0, CheckBox = 1, DropDown = 2, GroupBox = 4, Label = 5, ListBox = 6, OptionButton = 7, ScrollBar = 8, Spinner = 9;

    /// <summary>Twelve words and twelve numbers in the first two columns, for the lists to show.</summary>
    static void Fill(dynamic sheet)
    {
        for (var i = 1; i <= 12; i++)
        {
            sheet.Cells[i, 1].Value2 = "Item " + i;
            sheet.Cells[i, 2].Value2 = i * 10;
        }
    }

    /// <summary>Every kind of form control once as it is new, and buttons, check boxes and labels in their settings.</summary>
    static void FormKinds(dynamic app, dynamic book)
    {
        dynamic sheet = book.Worksheets[1];
        sheet.Name = "Data";
        Fill(sheet);
        foreach (var kind in (int[])[Button, CheckBox, DropDown, GroupBox, Label, ListBox, OptionButton, ScrollBar, Spinner])
            sheet.Shapes.AddFormControl(kind, 200, 10 + kind * 45, 100, 36);
        dynamic more = book.Worksheets.Add();
        more.Name = "Settings";
        var y = 10.0;
        dynamic Add(int kind, double height = 24)
        {
            dynamic shape = more.Shapes.AddFormControl(kind, 200.0, y, 130.0, height);
            y += height + 12;
            return shape;
        }
        dynamic plain = Add(Button);
        plain.OLEFormat.Object.Text = "Plain";
        dynamic named = Add(Button);
        named.Name = "My button";
        named.OLEFormat.Object.Text = "Line one\nLine two";
        Try("bold", () => named.OLEFormat.Object.Characters(1, 4).Font.Bold = true);
        dynamic off = Add(Button);
        off.ControlFormat.Enabled = false;
        dynamic printed = Add(Button);
        printed.ControlFormat.PrintObject = true;
        dynamic free = Add(Button);
        free.Placement = 3;
        Try("locked", () => free.OLEFormat.Object.Locked = false);
        Try("locked text", () => free.ControlFormat.LockedText = false);
        dynamic aligned = Add(Button);
        Try("align", () => { aligned.OLEFormat.Object.HorizontalAlignment = -4131; aligned.OLEFormat.Object.VerticalAlignment = -4107; });
        dynamic calls = Add(Button);
        Try("macro", () => calls.OnAction = "DoIt");
        dynamic told = Add(Button);
        told.AlternativeText = "What it does";
        Try("title", () => told.Title = "A title");
        dynamic on = Add(CheckBox);
        on.ControlFormat.Value = 1;
        on.ControlFormat.LinkedCell = "$D$1";
        dynamic mixed = Add(CheckBox);
        mixed.ControlFormat.Value = 2;
        mixed.ControlFormat.LinkedCell = "Data!$D$2";
        Try("3d", () => mixed.OLEFormat.Object.Display3DShading = true);
        dynamic colored = Add(CheckBox);
        Try("fill", () => { colored.Fill.Visible = -1; colored.Fill.Solid(); colored.Fill.ForeColor.RGB = 0x00CCFF; });
        Try("line", () => { colored.Line.Visible = -1; colored.Line.ForeColor.RGB = 0xFF0000; colored.Line.Weight = 1.5; });
        dynamic label = Add(Label);
        label.OLEFormat.Object.Text = "A label's text";
        dynamic hidden = Add(CheckBox);
        hidden.Visible = 0;
        Try("group", () => { dynamic both = more.Shapes.Range(new object[] { (string)named.Name, (string)label.Name }).Group(); both.Name = "Two controls"; });
    }

    /// <summary>Lists: from cells and of their own, one or several choices, lines, linked cells.</summary>
    static void FormLists(dynamic app, dynamic book)
    {
        dynamic sheet = book.Worksheets[1];
        sheet.Name = "Data";
        Fill(sheet);
        var y = 10.0;
        dynamic Add(int kind, double height)
        {
            dynamic shape = sheet.Shapes.AddFormControl(kind, 200.0, y, 130.0, height);
            y += height + 12;
            return shape;
        }
        dynamic fromCells = Add(ListBox, 80);
        fromCells.ControlFormat.ListFillRange = "$A$1:$A$12";
        fromCells.ControlFormat.LinkedCell = "$D$1";
        fromCells.ControlFormat.Value = 3;
        dynamic own = Add(ListBox, 60);
        foreach (var item in (string[])["one", "two", "three", "\u00FCbrig", "\u4E94"])
            own.ControlFormat.AddItem(item);
        own.ControlFormat.Value = 2;
        dynamic several = Add(ListBox, 80);
        several.ControlFormat.ListFillRange = "$A$1:$A$6";
        several.ControlFormat.MultiSelect = -4154;
        Try("select", () => several.OLEFormat.Object.Selected = new object[] { false, true, false, true, false, false });
        dynamic extended = Add(ListBox, 80);
        extended.ControlFormat.ListFillRange = "$A$1:$A$6";
        extended.ControlFormat.MultiSelect = 3;
        dynamic shaded = Add(ListBox, 50);
        shaded.ControlFormat.ListFillRange = "$B$1:$B$3";
        Try("3d", () => shaded.OLEFormat.Object.Display3DShading = true);
        dynamic drop = Add(DropDown, 20);
        drop.ControlFormat.ListFillRange = "$A$1:$A$12";
        drop.ControlFormat.LinkedCell = "$D$2";
        drop.ControlFormat.Value = 5;
        drop.ControlFormat.DropDownLines = 6;
        dynamic ownDrop = Add(DropDown, 20);
        foreach (var item in (string[])["red", "green", "blue"])
            ownDrop.ControlFormat.AddItem(item);
        ownDrop.ControlFormat.Value = 1;
        dynamic plain = Add(DropDown, 20);
        Try("3d", () => plain.OLEFormat.Object.Display3DShading = true);
        dynamic other = book.Worksheets.Add();
        other.Name = "Other sheet";
        dynamic away = other.Shapes.AddFormControl(ListBox, 100, 10, 120, 80);
        away.ControlFormat.ListFillRange = "Data!$A$2:$A$9";
        away.ControlFormat.LinkedCell = "Data!$E$1";
        Try("macro", () => away.OnAction = "Chosen");
        dynamic wide = other.Shapes.AddFormControl(ListBox, 100, 110, 120, 80);
        wide.ControlFormat.ListFillRange = "Data!$A$1:$B$12";
    }

    /// <summary>Option buttons in and out of frames.</summary>
    static void FormGroups(dynamic app, dynamic book)
    {
        dynamic sheet = book.Worksheets[1];
        dynamic Add(int kind, double x, double y, double width, double height, string text)
        {
            dynamic shape = sheet.Shapes.AddFormControl(kind, x, y, width, height);
            shape.OLEFormat.Object.Text = text;
            return shape;
        }
        Add(OptionButton, 20, 10, 80, 18, "free 1");
        dynamic second = Add(OptionButton, 20, 30, 80, 18, "free 2");
        second.ControlFormat.Value = 1;
        second.ControlFormat.LinkedCell = "$H$1";
        Add(GroupBox, 120, 5, 120, 90, "First frame");
        Add(OptionButton, 130, 25, 80, 18, "a1");
        dynamic chosen = Add(OptionButton, 130, 45, 80, 18, "a2");
        chosen.ControlFormat.Value = 1;
        Add(OptionButton, 130, 65, 80, 18, "a3");
        dynamic frame = Add(GroupBox, 260, 5, 120, 90, "Second frame");
        Try("3d", () => frame.OLEFormat.Object.Display3DShading = true);
        dynamic first = Add(OptionButton, 270, 25, 80, 18, "b1");
        first.ControlFormat.LinkedCell = "$H$2";
        Add(OptionButton, 270, 45, 80, 18, "b2");
        Add(OptionButton, 20, 50, 80, 18, "free 3");
        dynamic last = Add(OptionButton, 20, 70, 80, 18, "free 4");
        Try("3d", () => last.OLEFormat.Object.Display3DShading = true);
    }

    /// <summary>Scroll bars and spinners.</summary>
    static void FormNumbers(dynamic app, dynamic book)
    {
        dynamic sheet = book.Worksheets[1];
        dynamic Add(int kind, double x, double y, double width, double height) => sheet.Shapes.AddFormControl(kind, x, y, width, height);
        void Set(dynamic control, int least, int most, int value, int small, int large)
        {
            control.ControlFormat.Min = least;
            control.ControlFormat.Max = most;
            control.ControlFormat.Value = value;
            control.ControlFormat.SmallChange = small;
            if (large > 0)
                control.ControlFormat.LargeChange = large;
        }
        dynamic bar = Add(ScrollBar, 20, 10, 16, 120);
        Set(bar, 5, 250, 77, 3, 25);
        bar.ControlFormat.LinkedCell = "$H$1";
        dynamic across = Add(ScrollBar, 60, 10, 160, 16);
        across.ControlFormat.Value = 30;
        Try("3d", () => across.OLEFormat.Object.Display3DShading = true);
        Add(ScrollBar, 60, 40, 60, 60);
        dynamic spin = Add(Spinner, 20, 150, 16, 30);
        Set(spin, 0, 30000, 1200, 100, 0);
        spin.ControlFormat.LinkedCell = "$H$2";
        dynamic other = Add(Spinner, 60, 150, 40, 20);
        Try("3d", () => other.OLEFormat.Object.Display3DShading = true);
    }

    /// <summary>A dialog sheet, the one place of fields for text.</summary>
    static void FormDialog(dynamic app, dynamic book)
    {
        dynamic dialog = ExcelSession.Call((object)book.Sheets, "Add", [("Type", -4116)])!;
        dialog.DialogFrame.Caption = "Asked";
        dynamic Add(string what, double x, double y, double width, double height) =>
            ExcelSession.Call(ExcelSession.Call((object)dialog, what, [])!, "Add", [("Left", x), ("Top", y), ("Width", width), ("Height", height)])!;
        var left = (double)dialog.DialogFrame.Left;
        var top = (double)dialog.DialogFrame.Top;
        Try("text", () => { dynamic text = Add("EditBoxes", left + 10, top + 30, 90, 18); text.Text = "typed"; text.InputType = 1; });
        Try("lines", () => { dynamic lines = Add("EditBoxes", left + 10, top + 55, 90, 40); lines.MultiLine = true; lines.DisplayVerticalScrollBar = true; });
        Try("secret", () => { dynamic secret = Add("EditBoxes", left + 10, top + 100, 90, 18); secret.PasswordEdit = true; });
        Try("key", () => { dynamic box = Add("CheckBoxes", left + 110, top + 30, 60, 18); box.Accelerator = "C"; });
        Try("list", () => Add("DropDowns", left + 110, top + 55, 60, 18));
        Try("group", () => Add("GroupBoxes", left + 110, top + 80, 60, 30));
        Try("ok", () => { dynamic ok = Add("Buttons", left + 110, top + 115, 60, 18); ok.DefaultButton = true; ok.DismissButton = true; ok.Accelerator = "K"; });
    }

    /// <summary>ActiveX controls, where this Excel lets them be made.</summary>
    static void ActiveX(dynamic app, dynamic book)
    {
        dynamic sheet = book.Worksheets[1];
        Fill(sheet);
        var y = 10.0;
        foreach (var kind in (string[])["CommandButton", "CheckBox", "OptionButton", "TextBox", "Label", "ComboBox", "ListBox", "SpinButton", "ScrollBar", "ToggleButton", "Image"])
        {
            Try(kind, () =>
            {
                dynamic made = ExcelSession.Call(ExcelSession.Call((object)sheet, "OLEObjects", [])!, "Add", [("ClassType", $"Forms.{kind}.1"), ("Left", 200.0), ("Top", y), ("Width", 110.0), ("Height", 26.0)])!;
                if (kind is "CheckBox" or "ComboBox" or "SpinButton")
                    made.LinkedCell = "$D$" + (int)(y / 32 + 1);
                if (kind is "ComboBox" or "ListBox")
                    made.ListFillRange = "$A$1:$A$5";
            });
            y += 32;
        }
    }
}
