using System.Text;
using FreeSlate;
using FreeSlate.Drawing;
using FreeSlate.Opc;
using FreeSlate.Rendering;
using FreeSlate.Xlsx;

namespace XlsxCheck.Edits;

/// <summary>Pictures of cells: how they are made, changed and kept in the file. Places, sizes and formulas are Excel's.</summary>
public sealed class LivePictureSteps : SmallSteps
{
    public override string Name => "live";

    /// <summary>A picture of one pixel (PNG), the file of an ordinary picture.</summary>
    static readonly byte[] Dot = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

    static string Where(SheetDrawing d) => FormattableString.Invariant($"{Math.Round(d.Left, 2)},{Math.Round(d.Top, 2)} {Math.Round(d.Width, 2)}x{Math.Round(d.Height, 2)}");

    public override void Run(string folder)
    {
        var path = Path.Combine(folder, "live.xlsx");
        using (var book = Workbook.Create("Sheet1", "Sheet2"))
        {
            book.Culture = Culture.DeDE;
            var (sheet, other) = (book.Sheets[0], book.Sheets[1]);
            (sheet["A1"], sheet["B2"], other["B2"]) = ("Head", 1234.5, "other");
            book.Names.Set("Area", "=Sheet1!$A$1:$B$3");

            var camera = sheet.AddLinkedPicture("=$A$1:$C$5", 249.75, 9.75);
            Is("a picture of cells is as large as they are", "249.75,9.75 180x75", Where(camera));
            Is("what it is", (DrawingKind.Picture, "$A$1:$C$5", DrawingPlacement.Move), (camera.Kind, camera.Formula, camera.Placement));
            Is("the file it keeps is a metafile", " EMF", Encoding.ASCII.GetString(camera.Picture!, 40, 4));

            var plain = sheet.AddPicture(Dot, 450, 9.75, 100, 60);
            Is("an ordinary picture has no formula", "", plain.Formula);
            plain.Look.Lined = true;
            plain.Crop = (0.1, 0, 0, 0);
            plain.Formula = "=Sheet2!$B$2:$C$3";
            Is("given one it takes the size of its cells", "460,9.75 120x30", Where(plain));
            Is("what it shows then", "Sheet2!$B$2:$C$3", plain.Formula);
            Is("nothing is cut off, and no line is left", (0.0, 0.0, 0.0, 0.0, false), (plain.Crop.Left, plain.Crop.Top, plain.Crop.Right, plain.Crop.Bottom, plain.Look.Lined));
            plain.Formula = "Area";
            Is("a name of cells", ("Area", "460,9.75 120x45"), (plain.Formula, Where(plain)));
            plain.Formula = "Sheet2!$B$2:$C$3";

            foreach (var refused in new[] { "=1+1", "$A$1:$B$2,$C$3", "OFFSET($A$1,0,0,2,2)", "INDIRECT(\"A1\")", "Nowhere" })
                Refused<InvalidOperationException>($"{refused} is refused", () => plain.Formula = refused);
            Is("and leaves it as it was", "Sheet2!$B$2:$C$3", plain.Formula);
            Refused<InvalidOperationException>("no picture of a chart's cells on a line", () => sheet.AddLine(800, 300, 850, 310).Formula = "$A$1");

            // Its size goes with its cells until somebody sizes it.
            var width = sheet.ColumnWidth(1);
            book.History.Begin("wider");
            sheet.SetColumnWidth("B", width * 2);
            Is("a column wider", "249.75,9.75 236.25x75", $"249.75,9.75 {Where(camera)[(Where(camera).IndexOf(' ') + 1)..]}");
            Is("one of other cells stays", "120x30", Where(plain)[(Where(plain).IndexOf(' ') + 1)..]);
            book.History.Undo();
            Is("undone", "249.75,9.75 180x75", Where(camera));
            other.SetRowHeight("2", 30);
            Is("a row of another sheet higher", "460,9.75 120x45", Where(plain));
            other.SetRowHeight("2", 15);
            camera.Width = 300;
            sheet.SetColumnWidth("B", width * 2);
            Is("one sized by hand keeps its size", "300x75", Where(camera)[(Where(camera).IndexOf(' ') + 1)..]);
            sheet.SetColumnWidth("B", width);
            camera.Width = 180;

            // Its cells are followed.
            sheet.InsertRows(2, 1);
            Is("a row put in", "$A$1:$C$6", camera.Formula);
            sheet.DeleteRows(2, 1);
            Is("and taken out", "$A$1:$C$5", camera.Formula);
            book.RenameSheet(other, "My other");
            Is("the sheet named anew", "'My other'!$B$2:$C$3", plain.Formula);

            // A picture of itself, and two that show each other.
            var self = sheet.AddLinkedPicture("$D$8:$G$12", 249.75, 120);
            var (first, second) = (sheet.AddLinkedPicture("$J$1:$K$4", 700, 200), sheet.AddLinkedPicture("$L$14:$M$17", 600, 10));
            Is("they are painted", true, new SheetWindow(sheet, 1200, 700).Paint().Items.Count > 0);
            foreach (var one in new[] { self, first, second })
                one.Delete();

            // In a group.
            var shape = sheet.AddShape("ellipse", 20, 200, 60, 40);
            var third = sheet.AddLinkedPicture("$A$1:$B$2", 100, 200);
            var group = sheet.Group(shape, third);
            var member = group.Members[1];
            Is("a member of a group", ("$A$1:$B$2", "100,200 120x30"), (member.Formula, Where(member)));
            member.Formula = "$A$1:$B$4";
            Is("given other cells", ("$A$1:$B$4", "100,200 120x60", "20,200 200x60"), (member.Formula, Where(member), Where(group)));
            Is("taken apart", "$A$1:$B$4", group.Ungroup()[1].Formula);
            foreach (var one in sheet.Drawings.Skip(3).ToList())
                one.Delete();

            // Without its formula it is an ordinary picture that looks as before.
            book.History.Begin("no formula");
            var kept = plain.Picture;
            plain.Formula = "";
            Is("without its formula", ("", "460,9.75 120x30", DrawingKind.Picture), (plain.Formula, Where(plain), plain.Kind));
            Is("it looks as before", true, plain.Picture!.AsSpan().SequenceEqual(kept));
            book.History.Undo();
            Is("undone", "'My other'!$B$2:$C$3", plain.Formula);

            // A copy of its sheet shows the cells of the copy, with an image of its own.
            var copy = book.CopySheet(sheet);
            Is("copied", ("$A$1:$C$5", "'My other'!$B$2:$C$3"), (copy.Drawings[0].Formula, copy.Drawings[1].Formula));
            book.Save(path);
            copy["B2"] = "changed";
            var before = camera.Picture;
            var changed = Path.Combine(folder, "live-changed.xlsx");
            book.Save(changed);
            using var saved = Workbook.Open(changed);
            Is("the image of the copy is painted anew", (true, false), (saved.Sheets[0].Drawings[0].Picture!.AsSpan().SequenceEqual(before), saved.Sheets[^1].Drawings[0].Picture!.AsSpan().SequenceEqual(before)));
        }
        using (var package = OpcPackage.Open(path))
        {
            var markup = Encoding.UTF8.GetString(package.ReadBytes(package.PartNames.First(n => n.EndsWith("/drawing1.xml", StringComparison.Ordinal))));
            Is("the file names the cells", (true, true), (markup.Contains("cellRange=\"$A$1:$C$5\"", StringComparison.Ordinal), markup.Contains("{84589F7E-364E-4C9E-8A38-B11213B215E9}", StringComparison.Ordinal)));
            Is("and has nothing for old versions", 2, markup.Split("Requires=\"a14\"").Length - 1);
            Is("no image is left over", 4, package.PartNames.Count(n => n.StartsWith("/xl/media/", StringComparison.Ordinal)));
        }
        using (var book = Workbook.Open(path))
        {
            // The width of the columns of a new workbook is that of the user's Excel.
            book.Culture = Culture.DeDE;
            Is("opened again", ("$A$1:$C$5", "249.75,9.75 180x75"), (book.Sheets[0].Drawings[0].Formula, Where(book.Sheets[0].Drawings[0])));
            book.Sheets[0].Drawings[0].Delete();
            Is("deleted", "'My other'!$B$2:$C$3", book.Sheets[0].Drawings[0].Formula);
        }
        Printed(Path.Combine(folder, "live-printed.xlsx"));
        Marked();
    }

    /// <summary>The corners of cells with notes and of cells that fail a check are in their picture as in the window, not so where nothing is checked (measured).</summary>
    void Marked()
    {
        using var book = Workbook.Create("Sheet");
        var sheet = book.Sheets[0];
        sheet.SetNumberFormat("A2", "@");
        sheet["A2"] = "34";
        sheet.SetNote("B3", "a note");
        sheet.AddLinkedPicture("$A$1:$C$4", 300, 30);
        (int Green, int Red) Marks()
        {
            var colors = new SheetWindowColors();
            var (green, red) = (0, 0);
            void Look(IEnumerable<SceneItem> items)
            {
                foreach (var item in items)
                {
                    if (item is IHoldsItems holds)
                        Look(holds.Items);
                    else if (item is RectItem { Color: var c })
                        (green, red) = (green + (Rgb(c) == colors.Error ? 1 : 0), red + (Rgb(c) == colors.Note ? 1 : 0));
                }
            }
            Look(new SheetWindow(sheet, 900, 300).Paint().Items);
            return (green, red);
            static uint Rgb(RgbColor c) => (uint)Math.Round(c.R * 255) << 16 | (uint)Math.Round(c.G * 255) << 8 | (uint)Math.Round(c.B * 255);
        }
        Is("the marks of cells are in their picture too", (12, 12), Marks());
        book.BackgroundChecking = false;
        Is("those of checks only where the workbook is checked", (0, 12), Marks());
    }

    /// <summary>On paper the cells of a sheet with printed gridlines and headings come with them; the pictures beside such a picture last as long as their page.</summary>
    void Printed(string path)
    {
        using (var book = Workbook.Create("Sheet", "Lined"))
        {
            var (sheet, lined) = (book.Sheets[0], book.Sheets[1]);
            (lined["A1"], lined["B2"]) = ("inside", 5.0);
            lined.PageSetup = lined.PageSetup with { GridLines = true, Headings = true };
            sheet.AddLinkedPicture("Lined!$A$1:$C$3", 6, 6);
            sheet.AddPicture(Dot, 6, 100, 60, 40);
            book.Save(path);
        }
        var page = XlsxConverter.ToScenes(path)[0];
        GC.Collect();
        var (texts, pictures) = (new List<string>(), 0);
        void Look(IEnumerable<SceneItem> items)
        {
            foreach (var item in items)
            {
                switch (item)
                {
                    case IHoldsItems holds: Look(holds.Items); break;
                    case TextItem text: texts.Add(text.Text); break;
                    case SvgTextItem text: texts.Add(text.Text); break;
                    case ShapePathItem { Fill: PictureFill picture }: pictures += Pictures.Get(picture.Image) != null ? 1 : 0; break;
                }
            }
        }
        Look(page.Items);
        Is("the printed picture has its sheet's headings", "1 2 3 A B C", string.Join(' ', texts.Where(t => t.Length == 1 && t != "5").Order(StringComparer.Ordinal)));
        Is("the picture after it is there", 1, pictures);
    }
}
