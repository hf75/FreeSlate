using System.Globalization;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using XlsxCheck.Vba;

namespace XlsxCheck.ActiveX;

/// <summary>
/// ActiveX controls on sheets as files keep them, as programs change and make them, and as the mouse and the keys work them. The Excel at hand
/// starts no such controls: that it opens the files is checked by <c>activex ask</c>.
/// </summary>
public sealed partial class ActiveXSteps : SmallSteps
{
    public override string Name => "activex";

    public override void Run(string folder)
    {
        OldFiles();
    }

    static string Text(FormattableString text) => text.ToString(CultureInfo.InvariantCulture);

    /// <summary>What a file says of a control: its class, name, place, cells and all properties.</summary>
    static string Said(ActiveXControl control)
    {
        var at = control.Drawing;
        return Text($"{control.ProgramId} {at.Name} {at.Left:0},{at.Top:0} {at.Width:0}x{at.Height:0}{(at.Hidden ? " hidden" : "")} {control.LinkedCell} {control.InputRange} ")
            + string.Join(' ', control.PropertyNames.Select(p => p + "=" + control[p] switch { byte[] picture => picture.Length + " bytes", VbaControlFont font => font.ToString(), var value => Convert.ToString(value, CultureInfo.InvariantCulture) }));
    }

    static string Said(Worksheet sheet) => string.Join("\n", Controls(sheet).ConvertAll(Said));

    /// <summary>Compares two such texts, and says of others only where they part.</summary>
    void Alike(string what, string wanted, string got)
    {
        var at = wanted.Zip(got).TakeWhile(p => p.First == p.Second).Count();
        Is(what, wanted == got ? "" : wanted[Math.Max(0, at - 30)..Math.Min(wanted.Length, at + 60)], wanted == got ? "" : got[Math.Max(0, at - 30)..Math.Min(got.Length, at + 60)]);
    }

    static List<ActiveXControl> Controls(Worksheet sheet) => [.. sheet.Drawings.Select(d => d.ActiveX).OfType<ActiveXControl>()];

    /// <summary>The controls of files of Excel 97 to 2003 and of binary ones.</summary>
    void OldFiles()
    {
        var made = SheetFormSteps.Make();
        var sheet = made.Book.Sheets[0];
        SheetFormSteps.Control(sheet, "Word").Value = "words";
        SheetFormSteps.Control(sheet, "Go")["BackColor"] = 0x00C0FF;
        SheetFormSteps.Control(sheet, "Choice").Drawing.Hidden = true;
        // In the VML drawing too, which is all a binary workbook has of them.
        (SheetFormSteps.Control(sheet, "Yes").LinkedCell, SheetFormSteps.Control(sheet, "Choice").InputRange) = ("F1", "H1:H3");
        sheet.AddControl(ControlKind.CheckBox, 200, 10, 80, 16);
        var said = Said(sheet);
        foreach (var format in (WorkbookFormat[])[WorkbookFormat.Excel97, WorkbookFormat.Binary, WorkbookFormat.OpenXml])
        {
            var file = made.Book.ToArray(format);
            using var read = Workbook.Open(file);
            read.Culture = made.Book.Culture;
            Alike($"the controls of {format}", said, Said(read.Sheets[0]));
            Is($"beside a form control in {format}", 1, read.Sheets[0].Drawings.Count(d => d.Control != null));
            using var again = Workbook.Open(read.ToArray(WorkbookFormat.OpenXml));
            again.Culture = made.Book.Culture;
            Alike($"and saved again from {format}", said, Said(again.Sheets[0]));
            // The macros of the file know them.
            var excel = new ExcelApplication();
            excel.Open(read);
            read.Macros!["Module1"]!.Code = "Public Function Told() As String\r\n    Told = Sheet1.Word.Text & \" \" & Sheet1.OLEObjects(\"Go\").progID & \" \" & Sheet1.Choice.ListCount\r\nEnd Function\r\n";
            Is($"for macros of {format}", "words Forms.CommandButton.1 3", read.Macros.RunAsync("Module1.Told", []).AsTask().WaitAsync(TimeSpan.FromSeconds(30)).GetAwaiter().GetResult().ToText());
        }
        var old = made.Book.ToArray(WorkbookFormat.Excel97);
        foreach (var (what, left, change) in ((string, int, Func<byte[], byte[]?>)[])
        [
            ("cut off within the second", 1, b => b[..100]), ("empty", 0, _ => []), ("gone", 0, _ => null), ("of a class that is another's", 4, b => [.. Enumerable.Repeat((byte)7, 16), .. b[16..]]),
            ("with counts beyond its end", 4, b => [.. b[..18], 0xFF, 0xFF, .. b[20..]]),
        ])
        {
            var root = CompoundStorage.Read(old);
            var damaged = new CompoundStorage(CompoundStorage.RootName) { ClassId = root.ClassId };
            foreach (var storage in root.Storages)
                damaged.Add(storage);
            foreach (var (name, data) in root.Streams)
            {
                if ((name == "Ctls" ? change(data) : data) is { } kept)
                    damaged.Set(name, kept);
            }
            using var read = Workbook.Open(damaged.ToArray());
            var controls = Controls(read.Sheets[0]);
            Is($"the stream of all controls {what}", left, controls.Count);
            controls.ForEach(c => _ = Said(c));
        }
        // Behind a password the contents of controls are not written, for everybody could read them.
        using var secret = Workbook.Open(made.Book.ToArray(WorkbookFormat.Excel97, "secret"), "secret");
        Is("a file with a password", 0, Controls(secret.Sheets[0]).Count);
    }
}
