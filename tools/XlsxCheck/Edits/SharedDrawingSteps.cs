using System.Text;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;

namespace XlsxCheck.Edits;

/// <summary>Notes and controls in the one drawing of the older kind a sheet has for its objects, beside the one with the pictures of its headers.</summary>
public sealed class SharedDrawingSteps : SmallSteps
{
    public override string Name => "shared";

    const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    const string Header = "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">"
        + "<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"9\"/></o:shapelayout><v:shape id=\"CH\" o:spid=\"_x0000_s9217\" style='width:10pt;height:10pt'></v:shape></xml>";

    static string Ids(Worksheet sheet) => string.Join(' ', LegacyDrawing.Of(sheet)?.Shapes.Select(s => $"{s.Type}{s.Id}") ?? []);

    static string Notes(Worksheet sheet) => string.Join(' ', sheet.Notes.Select(n => $"{n.Cell}:{n.Text}"));

    public override void Run(string folder)
    {
        var path = Path.Combine(folder, "shared.xlsx");
        using (var book = Workbook.Create("Controls first", "Notes first"))
        {
            var (sheet, other) = (book.Sheets[0], book.Sheets[1]);
            var id = SheetParts.Add(book.Package, sheet.Part!, "/xl/drawings/vmlDrawing9.vml", Encoding.UTF8.GetBytes(Header), Relationships + "/vmlDrawing", "application/vnd.openxmlformats-officedocument.vmlDrawing");
            RangeEditor.Insert(sheet, "legacyDrawingHF", $"<legacyDrawingHF xmlns=\"{Main}\" xmlns:r=\"{Relationships}\" r:id=\"{id}\"/>");
            sheet.MarkupChanged();
            sheet.AddControl(ControlKind.CheckBox, 200, 40, 90, 18);
            sheet["B2"] = 1.0;
            sheet.SetNote("B2", "words");
            Is("a note beside a control", "Checkbox10241 Note10242", Ids(sheet));
            Is("is found", ("B2:words", 1), (Notes(sheet), sheet.Controls.Count));
            Is("the header's drawing is left alone", Header, Encoding.UTF8.GetString(book.Package.ReadBytes("/xl/drawings/vmlDrawing9.vml")));
            sheet.InsertRows(0, 1);
            Is("a row put in", ("B3:words", 54.75), (Notes(sheet), sheet.Controls[0].Drawing.Top));
            sheet.CopyCells("B3", "D5");
            Is("copied with its cell", ("B3:words D5:words", "Checkbox10241 Note10242 Note10243"), (Notes(sheet), Ids(sheet)));
            sheet.AddControl(ControlKind.Button, 300, 40, 60, 18);
            Is("a button over them", "Checkbox10241 Note10242 Note10243 Button10244", Ids(sheet));

            other.SetNote("A1", "first");
            other.AddControl(ControlKind.Spinner, 100, 10, 15, 30);
            Is("a control beside a note", "Note11265 Spin11266", Ids(other));
            sheet.CopyCells("B3", other, "A3");
            Is("a note of the other sheet", ("A1:first A3:words", "Note11265 Spin11266 Note11267"), (Notes(other), Ids(other)));
            book.Save(path);
        }
        using (var book = Workbook.Open(path))
        {
            var sheet = book.Sheets[0];
            Is("opened again", ("B3:words D5:words", 2), (Notes(sheet), sheet.Controls.Count));
            sheet.RemoveNote(2, 1);
            sheet.RemoveNote(4, 3);
            Is("without notes", ("Checkbox10241 Button10244", 2), (Ids(sheet), sheet.Controls.Count));
            foreach (var drawing in sheet.Drawings.ToList())
                drawing.Delete();
            Is("without controls", (false, true), (LegacyDrawing.PartOf(sheet) != null, book.Package.Exists("/xl/drawings/vmlDrawing9.vml")));
            var other = book.Sheets[1];
            other.Drawings[0].Delete();
            Is("the notes stay", ("A1:first A3:words", "Note11265 Note11267"), (Notes(other), Ids(other)));
            other.RemoveNote(0, 0);
            other.RemoveNote(2, 0);
            Is("the last note takes the drawing with it", false, LegacyDrawing.PartOf(other) != null);
        }
    }
}

/// <summary>Objects copied on their own, each kind of them, on their sheet and to another.</summary>
public sealed class ObjectCopySteps : SmallSteps
{
    public override string Name => "copies";

    static string Where(SheetDrawing d) => FormattableString.Invariant($"{d.Name} {Math.Round(d.Left, 2)},{Math.Round(d.Top, 2)} {Math.Round(d.Width, 2)}x{Math.Round(d.Height, 2)}");

    static readonly byte[] Dot = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");

    static readonly byte[] Ink = Encoding.UTF8.GetBytes("<ink xmlns=\"http://www.w3.org/2003/InkML\"><definitions><brush xml:id=\"b\"><brushProperty name=\"width\" value=\"0.05\" units=\"cm\"/></brush></definitions><trace brushRef=\"#b\">0 0,1000 1000,2000 0</trace></ink>");

    public override void Run(string folder)
    {
        var path = Path.Combine(folder, "copies.xlsx");
        using (var book = Workbook.Create("Sheet", "Wide"))
        {
            var (sheet, wide) = (book.Sheets[0], book.Sheets[1]);
            for (var row = 0; row < 3; row++)
                (sheet[row, 0], sheet[row, 1]) = ("Item " + (row + 1), 3.0 - row);
            wide.SetColumnWidth("A", 30);
            var shape = sheet.AddShape("rect", 200, 10, 60, 30, "words");
            shape.Macro = "Module1.Go";
            shape.Link = new ObjectLink(null, "Wide!B2", "there");
            var turned = sheet.AddShape("rightArrow", 200, 60, 80, 20);
            turned.Rotation = 90;
            var picture = sheet.AddPicture(Dot, 300, 10, 40, 40);
            picture.Name = "My dot";
            var chart = sheet.AddChart(ChartKind.Column, "$A$1:$B$3", 400, 10, 200, 120).Drawing;
            var box = sheet.AddControl(ControlKind.CheckBox, 200, 150, 90, 18);
            (box.LinkedCell, box.Text) = ("$D$1", "Check me");
            var member = sheet.AddControl(ControlKind.Button, 300, 150, 60, 20);
            var group = sheet.Group(sheet.AddShape("ellipse", 300, 180, 40, 20), member.Drawing);
            var file = sheet.AddEmbedded("words"u8.ToArray(), "note.txt", 400, 150);
            var line = sheet.AddSignatureLine("A. Person", 200, 220);
            var ink = sheet.AddInk(Ink, 400, 220);
            var cells = sheet.AddLinkedPicture("$A$1:$B$3", 500, 150);

            Is("a shape", "Rectangle 9 10,300 60x30", Where(shape.CopyTo(sheet, 10, 300)));
            var copy = sheet.Drawings.Last(d => d.Kind == DrawingKind.Shape && d.Text == "words");
            Is("with what a click does", ("Module1.Go", "Wide!B2", "there"), (copy.Macro, copy.Link!.Location, copy.Link.Tip));
            Is("one that lies across", (Where(turned)[(Where(turned).IndexOf(' ') + 1)..].Split(' ')[^1], 90.0, 30.0, 320.0), (Where(turned.CopyTo(wide, 30, 320)).Split(' ')[^1], wide.Drawings[0].Rotation, wide.Drawings[0].Left, wide.Drawings[0].Top));
            Is("a picture somebody named", "My dot 10,10 40x40", Where(picture.CopyTo(wide, 10, 10)));
            Is("its file is shared", 1, book.Package.PartNames.Count(n => n.EndsWith(".png", StringComparison.Ordinal)));
            picture.Delete();
            Is("and stays with the copy", true, wide.Drawings[1].Picture!.AsSpan().SequenceEqual(Dot));
            var other = chart.CopyTo(wide, 100, 10);
            Is("a chart is another one", (true, true), (other.Chart != null, book.Package.PartNames.Count(n => n.StartsWith("/xl/charts/chart", StringComparison.Ordinal)) == 2));
            Is("of the cells of the first sheet", chart.Chart!.Series[0].Values, other.Chart!.Series[0].Values);
            var newer = sheet.AddChart(ChartKind.Waterfall, "$A$1:$B$3", 400, 300, 200, 120).Drawing;
            var (kept, names) = (newer.Chart!.Series[0].Values, book.Names.Count(n => n.Hidden));
            var twin = newer.CopyTo(wide, 100, 300);
            Is("one of a newer kind has names of its own", (ChartKind.Waterfall, kept, true, 2 * names), (twin.Chart!.Kind, twin.Chart.Series[0].Values, names > 0, book.Names.Count(n => n.Hidden)));
            newer.Delete();
            Is("which stay when the other goes", (kept, names), (twin.Chart.Series[0].Values, book.Names.Count(n => n.Hidden)));
            twin.Delete();
            Is("and go with it", 0, book.Names.Count(n => n.Hidden));
            var second = box.Drawing.CopyTo(sheet, 10, 350);
            Is("a check box", ("$D$1", "Check me", "10,350"), (second.Control!.LinkedCell, second.Control.Text, FormattableString.Invariant($"{second.Left},{second.Top}")));
            second.Control.Click();
            Is("they share their cell", (true, ControlState.On), (sheet["D1"], box.State));
            var there = box.Drawing.CopyTo(wide, 10, 60);
            there.Control!.Click();
            Is("on another sheet it has that sheet's", (true, ControlState.On), (wide["D1"], there.Control.State));
            var held = group.CopyTo(wide, 10, 100);
            Is("a group with a button in it", (2, "Button 2"), (held.Members.Count, held.Members[0].Name));
            held.Members[0].Control!.Text = "other";
            Is("the button is another one", ("Button 2", "other"), (member.Text, held.Members[0].Control!.Text));
            Is("an embedded file", "words", Encoding.UTF8.GetString(file.CopyTo(wide, 200, 200).Embedded!.Content!));
            Is("a line to sign on", "A. Person", line.CopyTo(wide, 10, 200).Signature!.Signer);
            Is("ink", (DrawingKind.Ink, true), (ink.CopyTo(wide, 300, 10).Kind, wide.Drawings.Single(d => d.Kind == DrawingKind.Ink).Ink!.AsSpan().SequenceEqual(ink.Ink)));
            Is("a picture of cells", ("$A$1:$B$3", "300,100"), (cells.CopyTo(wide, 300, 100).Formula, FormattableString.Invariant($"{wide.Drawings.Single(d => d.Formula.Length > 0).Left},{wide.Drawings.Single(d => d.Formula.Length > 0).Top}")));
            Refused<InvalidOperationException>("a member alone", () => group.Members[0].CopyTo(wide, 0, 0));
            var dialog = book.AddDialogSheet();
            Refused<InvalidOperationException>("a shape on a dialog sheet", () => shape.CopyTo(dialog, 0, 0));
            var ok = dialog.Drawings[1].CopyTo(dialog, 100, 100);
            Is("a button of a dialog", (4, ControlKind.Button, false), (dialog.Controls.Count, ok.Control!.Kind, dialog.DrawingPart != null));
            foreach (var one in sheet.Drawings.ToList())
                one.Delete();
            Is("the others go", (0, 9), (sheet.Drawings.Count, wide.Drawings.Count));
            book.Save(path);
        }
        using (var book = Workbook.Open(path))
        {
            var wide = book.Sheets[1];
            Is("opened again", (0, 9), (book.Sheets[0].Drawings.Count, wide.Drawings.Count));
            Is("the copies are whole", ("words", "other", 1), (Encoding.UTF8.GetString(wide.Drawings.Single(d => d.Embedded != null).Embedded!.Content!), wide.Drawings.Single(d => d.Kind == DrawingKind.Group).Members[0].Control!.Text, wide.Charts.Single().Series.Count));
        }
        Filters(path);
        Together();
    }

    /// <summary>Sheets copied together: what the objects of one name on another of them is on that one's copy.</summary>
    void Together()
    {
        using var book = Workbook.Create("One", "Two", "Three");
        var (one, two) = (book.Sheets[0], book.Sheets[1]);
        (one["A1"], one["A2"], one["A3"]) = (3.0, 2.0, 1.0);
        two.AddControl(ControlKind.CheckBox, 10, 10, 90, 18).LinkedCell = "One!$C$1";
        two.AddControl(ControlKind.CheckBox, 10, 30, 90, 18).LinkedCell = "Two!$C$1";
        two.AddControl(ControlKind.CheckBox, 10, 50, 90, 18).LinkedCell = "Three!$C$1";
        two.AddControl(ControlKind.DropDown, 10, 70, 90, 18).InputRange = "One!$A$1:$A$3";
        two.AddShape("rect", 120, 10, 60, 30).Formula = "=One!$A$2";
        two.AddChart(ChartKind.Column, "One!$A$1:$A$3", 200, 10, 200, 120);
        two.AddChart(ChartKind.Funnel, "One!$A$1:$A$3", 200, 150, 200, 120);
        var copy = book.CopySheets([one, two], after: book.Sheets[2])[1];
        Is("sheets copied together", "'One (2)'!$C$1 'Two (2)'!$C$1 Three!$C$1", string.Join(" ", copy.Controls.Take(3).Select(c => c.LinkedCell)));
        Is("the entries of a list", "'One (2)'!$A$1:$A$3", copy.Controls[3].InputRange);
        Is("the text of a cell", "'One (2)'!$A$2", copy.Drawings.Single(d => d.Formula.Length > 0).Formula);
        Is("charts of both sorts", "'One (2)'!$A$1:$A$3; 'One (2)'!$A$1:$A$3", string.Join("; ", copy.Charts.Select(c => c.Series[0].Values)));
        Is("the first ones as they were", "One!$C$1 One!$A$1:$A$3 One!$A$1:$A$3", $"{two.Controls[0].LinkedCell} {string.Join(" ", two.Charts.Select(c => c.Series[0].Values))}");
    }

    /// <summary>
    /// Slicers and timelines that go along with their cells, as Excel did it with a slicer: a copy has a name of its own and
    /// shows the same filter, one that is moved keeps its name, on another sheet too.
    /// </summary>
    void Filters(string path)
    {
        using (var book = Workbook.Create("Sheet", "Other"))
        {
            var (sheet, other) = (book.Sheets[0], book.Sheets[1]);
            foreach (var (row, region) in new[] { "Region", "North", "South", "East", "North", "West" }.Index())
                (sheet[row, 0], sheet[row, 1]) = (region, row == 0 ? "Sum" : (double)row);
            var slicer = sheet.AddSlicer(sheet.AddTable("A1:B6"), "Region", 200, 30, 100, 120);
            slicer.Caption = "Mine";
            sheet.CopyCells("D1:H12", "D21");
            Is("one that keeps its place stays alone", 1, sheet.Drawings.Count);
            slicer.Drawing.Placement = DrawingPlacement.Move;
            static string All(Worksheet s) => string.Join("; ", s.Drawings.Select(d => FormattableString.Invariant($"{Where(d)} {d.Slicer?.Caption} of {d.Slicer?.Cache.Slicers.Count}")));
            sheet.CopyCells("D1:H12", "D21");
            Is("copied with its cells", "Region 200,30 100x120 Mine of 2; Region 1 200,330 100x120 Mine of 2", All(sheet));
            sheet.CopyCells("D1:H12", other, "D2");
            Is("to another sheet", "Region 2 200,45 100x120 Mine of 3", All(other));
            slicer.Cache.Choose([slicer.Items[0]]);
            Is("they show one filter", ("East", "East"), (string.Join(" ", other.Slicers.Single().Items.Where(i => i.Chosen).Select(i => i.Caption)), string.Join(" ", sheet.Slicers.Last().Items.Where(i => i.Chosen).Select(i => i.Caption))));
            slicer.Cache.ClearFilter();
            Is("alone", "Region 3 10,400 100x120 Mine of 4", $"{Where(slicer.Drawing.CopyTo(sheet, 10, 400))} {sheet.Drawings[^1].Slicer?.Caption} of {slicer.Cache.Slicers.Count}");
            sheet.Drawings[^1].Delete();
            sheet.MoveCells("D1:H12", other, "J2");
            Is("moved to another sheet", ("Region 1 200,330 100x120 Mine of 3", "Region 2 200,45 100x120 Mine of 3; Region 488,45 100x120 Mine of 3"), (All(sheet), All(other)));
            Refused<InvalidOperationException>("a slicer in a group", () => other.Group(other.Drawings[0], other.AddShape("rect", 10, 10, 20, 20)));
            other.Drawings[^1].Delete();
            book.Save(path);
        }
        using (var book = Workbook.Open(path))
        {
            Is("kept in the file", ("Region 1", "Region 2 Region", 1), (string.Join(" ", book.Sheets[0].Slicers.Select(s => s.Name)), string.Join(" ", book.Sheets[1].Slicers.Select(s => s.Name)), book.SlicerCaches.Count));
            foreach (var sheet in book.Sheets)
            foreach (var one in sheet.Drawings.ToList())
                one.Delete();
            Is("gone with their filter", (0, 0), (book.SlicerCaches.Count, book.Package.PartNames.Count(n => n.Contains("slicer", StringComparison.OrdinalIgnoreCase))));
        }
    }
}
