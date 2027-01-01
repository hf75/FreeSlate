using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Rendering;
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
        Looks();
        Made();
        Worked();
        Turned();
        Bound();
        Heard();
        Tabbed();
        Grouped();
        GroupedBefore2010();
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
        // Behind a password the stream of all controls lies encrypted in another one, as Excel finds it there.
        var secret = made.Book.ToArray(WorkbookFormat.Excel97, "secret");
        using (var opened = Workbook.Open(secret, "secret"))
        {
            opened.Culture = made.Book.Culture;
            Alike("the controls behind a password", said, Said(opened.Sheets[0]));
        }
        var locked = CompoundStorage.Read(secret);
        Is("what such a file holds", ("Workbook encryption", -1, true), (string.Join(' ', locked.Streams.Select(s => s.Name).Where(n => n[0] >= ' ').Order(StringComparer.Ordinal)), secret.AsSpan().IndexOf("words"u8), old.AsSpan().IndexOf("words"u8) > 0));
        foreach (var (what, change) in ((string, Func<byte[], byte[]>)[])[("empty", _ => []), ("cut off in its head", b => b[..6]), ("cut off within", b => b[..(b.Length / 2)]), ("without its list", b => b[..^40]), ("of zeros", b => new byte[b.Length])])
        {
            var damaged = CompoundStorage.Read(secret);
            damaged.Set("encryption", change(damaged.Stream("encryption")!));
            using var read = Workbook.Open(damaged.ToArray(), "secret");
            Is($"the encrypted stream {what}", (1, 0), (read.Sheets.Count, Controls(read.Sheets[0]).Count));
        }
    }

    static IEnumerable<SceneItem> All(IEnumerable<SceneItem> items) => items.SelectMany(item => item is IHoldsItems inner ? All(inner.Items) : [item]);

    /// <summary>The words a sheet's window shows, and those of its printed pages.</summary>
    static string Words(Worksheet sheet, bool printed = false) =>
        string.Join('|', (printed ? sheet.Workbook.Pages(sheet.Name) : [new SheetWindow(sheet, 1200, 700).Paint()]).SelectMany(p => All(p.Items)).Select(item => item switch
        {
            TextItem text => text.Text,
            // A picture that fills a shape, a metafile among them, stands in what the scene defines.
            DefsItem { Markup: var markup } => string.Join('|', Shown().Matches(markup).Select(m => Drawn(m.Groups[1].Value)).Where(t => t.Length > 0)),
            _ => "",
        }).Where(t => t.Length > 0));

    [GeneratedRegex("<image [^>]*href=\"([^\"]+)\"")]
    private static partial Regex Shown();

    /// <summary>The words in a metafile as a scene has it.</summary>
    static string Drawn(string source) =>
        Pictures.Get(source) is ("image/svg+xml", var svg) ? string.Join('|', XDocument.Parse(Encoding.UTF8.GetString(svg)).Descendants().Where(e => e.Name.LocalName == "text").Select(e => e.Value)) : "";

    static string Kind(byte[]? picture) => picture == null ? "none" : picture.Length > 44 && picture.AsSpan(40, 4).SequenceEqual(" EMF"u8) ? "metafile" : "another";

    /// <summary>What becomes of the picture the file keeps of a control.</summary>
    void Looks()
    {
        using var book = SheetFormSteps.Make().Book;
        var sheet = book.Sheets[0];
        var (go, word) = (SheetFormSteps.Control(sheet, "Go"), SheetFormSteps.Control(sheet, "Word"));
        var other = word.Drawing.Picture!;
        book.History.Begin("first");
        go.Caption = "Start here";
        Is("one that is changed is drawn", ("metafile", true), (Kind(go.Drawing.Picture), other.AsSpan().SequenceEqual(word.Drawing.Picture)));
        Is("in the window and on paper", (true, true), (Words(sheet).Contains("Start here", StringComparison.Ordinal), Words(sheet, printed: true).Contains("Start here", StringComparison.Ordinal)));


        var first = go.Drawing.Picture!;
        var parts = Media(book);
        book.History.Begin("second");
        go.Caption = "Go on";
        go["Accelerator"] = "o";
        go["BackColor"] = 0x00FFFF;
        Is("the picture before goes", parts, Media(book));
        Is("its words are the new ones", (true, false), (Words(sheet).Contains("on", StringComparison.Ordinal), Words(sheet).Contains("Start", StringComparison.Ordinal)));
        var second = go.Drawing.Picture!;
        foreach (var format in (WorkbookFormat[])[WorkbookFormat.OpenXml, WorkbookFormat.Binary, WorkbookFormat.Excel97])
        {
            using var read = Workbook.Open(book.ToArray(format));
            var kept = SheetFormSteps.Control(read.Sheets[0], "Go");
            Is($"it is saved as {format}", (true, "Go on"), (kept.Drawing.Picture!.AsSpan().SequenceEqual(second), kept.Caption));
        }
        book.History.Undo();
        Is("undone", (true, "Start here"), (go.Drawing.Picture!.AsSpan().SequenceEqual(first), go.Caption));
        book.History.Redo();
        Is("done again", true, SheetFormSteps.Control(sheet, "Go").Drawing.Picture!.AsSpan().SequenceEqual(second));
        // The control goes by its own size, not by that of its picture alone.
        go = SheetFormSteps.Control(sheet, "Go");
        (go.Drawing.Width, go.Drawing.Height) = (144, 48);
        Is("a larger one has a larger picture", (192, 64), Size(go.Drawing.Picture!));
        Is("and says its size", (5080, 1693), go.Control!.Extent);
        go.Drawing.Left += 12;
        var moved = go.Drawing.Picture!;
        Is("one that is moved keeps its picture", (192, 64), Size(moved));
        // A list shows what its cells hold.
        var choice = sheet.Drawings.First(d => d.Name == "Choice");
        Is("a combo box shows its text alone", false, Words(sheet).Split('|').Count(w => w == "Red") > 1);
        choice.ActiveX!.Value = "Green";
        Is("the text it is given", 2, Words(sheet).Split('|').Count(w => w == "Green"));

        static int Media(Workbook book) => book.Package.PartNames.Count(n => n.StartsWith("/xl/media/", StringComparison.OrdinalIgnoreCase));

        // The bounds of the metafile, in pixels of its device.
        static (int, int) Size(byte[] picture) => (BitConverter.ToInt32(picture, 16) + 1, BitConverter.ToInt32(picture, 20) + 1);
    }
}
