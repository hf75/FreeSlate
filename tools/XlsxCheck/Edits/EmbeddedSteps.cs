using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Vba;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;

namespace XlsxCheck.Edits;

/// <summary>
/// Files embedded in sheets and ActiveX controls: what is read of them in all the forms files keep them in, and what
/// becomes of a file that is embedded. The size of an icon with a name, the names and the places are Excel's.
/// </summary>
public sealed class EmbeddedSteps : SmallSteps
{
    const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public override string Name => "embedded";

    static string Where(SheetDrawing d) => FormattableString.Invariant($"{Math.Round(d.Left, 2)},{Math.Round(d.Top, 2)} {Math.Round(d.Width, 2)}x{Math.Round(d.Height, 2)}");

    static string Words(byte[]? bytes) => Encoding.UTF8.GetString(bytes ?? []);

    public override void Run(string folder)
    {
        Files(folder);
        Forms();
        ActiveX(folder);
    }

    void Files(string folder)
    {
        var path = Path.Combine(folder, "embedded.xlsx");
        byte[] inner;
        using (var made = Workbook.Create("Inner"))
        {
            made.Sheets[0]["A1"] = "within";
            made.Save(Path.Combine(folder, "inner.xlsx"));
            inner = File.ReadAllBytes(Path.Combine(folder, "inner.xlsx"));
        }
        using (var book = Workbook.Create("Sheet1", "Sheet2"))
        {
            book.Culture = Culture.DeDE;
            var sheet = book.Sheets[0];
            book.History.Begin("embed");
            var note = sheet.AddEmbedded("some words"u8.ToArray(), @"C:\some\folder\note to embed.txt", 20, 20);
            Is("an icon with its name below", ("Object 1", "19.5,19.5 88.5x40.5", DrawingKind.Embedded, DrawingPlacement.Move, true), (note.Name, Where(note), note.Kind, note.Placement, note.Prints));
            Is("the file", ("Package", "note to embed.txt", "some words", true, false), (note.Embedded!.ProgramId, note.Embedded.FileName, Words(note.Embedded.Content), note.Embedded.IsIcon, note.Embedded.IsLinked));
            Is("no other kind of object", (null, null), (note.Control, note.ActiveX));
            var table = sheet.AddEmbedded(inner, "inner.xlsx", 180, 20);
            Is("a workbook is a part itself", ("Object 2", "Excel.Sheet.12", "Microsoft_Excel_Worksheet1.xlsx", inner.Length), (table.Name, table.Embedded!.ProgramId, table.Embedded.FileName, table.Embedded.Content!.Length));
            Refused<ArgumentException>("a file has a name", () => sheet.AddEmbedded(inner, @"C:\", 0, 0));
            Is("it is painted", true, new SheetWindow(sheet, 1200, 700).Paint().Items.Count > 0);
            var window = new SheetWindow(sheet, 1200, 700);
            var bounds = window.HitTest(120, 60);
            Is("the mouse meets it", "Object 1", bounds.Drawing?.Name);

            // Named, set and moved as any object.
            note.Name = "The note";
            note.Macro = "Go";
            note.Description = "What it is";
            note.Prints = false;
            note.Left = 60;
            Is("changed", ("The note", "Go", "What it is", false, "60,19.5 88.5x40.5"), (note.Name, note.Macro, note.Description, note.Prints, Where(note)));
            sheet.InsertRows(1, 2);
            Is("rows put in", "60,49.5 88.5x40.5", Where(note));
            sheet.DeleteRows(1, 2);

            // With others in a group.
            var shape = sheet.AddShape("rect", 20, 200, 60, 40);
            var group = sheet.Group(note, shape);
            Is("in a group", (2, DrawingKind.Embedded, "60,19.5 88.5x40.5"), (group.Members.Count, group.Members[0].Kind, Where(group.Members[0])));
            Is("the group's place", "20,19.5 128.5x220.5", Where(group));
            group.Left = 50;
            Is("moved with it", "90,19.5 88.5x40.5", Where(group.Members[0]));
            var apart = group.Ungroup();
            Is("taken apart", ("The note", "90,19.5 88.5x40.5", "some words"), (apart[0].Name, Where(apart[0]), Words(apart[0].Embedded!.Content)));
            note = apart[0];
            apart[1].Delete();

            // The program it belongs to gives it back changed.
            var copy = book.CopySheet(sheet);
            SheetDrawing Copied(string name) => copy.Drawings.First(d => d.Name == name);
            book.History.Begin("update");
            var icon = note.Picture;
            note.Embedded!.Update("other words"u8.ToArray());
            Is("another file", ("note to embed.txt", "other words", "some words"), (note.Embedded.FileName, Words(note.Embedded.Content), Words(Copied("The note").Embedded!.Content)));
            Is("its picture stays", true, note.Picture!.AsSpan().SequenceEqual(icon));
            table.Embedded!.Update(inner[..^0], icon);
            Is("another picture", (true, true), (table.Picture!.AsSpan().SequenceEqual(icon), !Copied("Object 2").Picture!.AsSpan().SequenceEqual(icon)));
            book.History.Undo();
            Is("undone", ("some words", false), (Words(note.Embedded.Content), table.Picture!.AsSpan().SequenceEqual(icon)));
            book.History.Redo();
            Is("done again", "other words", Words(note.Embedded.Content));

            // Taken off, with its file.
            book.History.Begin("delete");
            table.Delete();
            Is("deleted", 1, sheet.Drawings.Count);
            book.Save(path);
            book.History.Undo();
            var kept = sheet.Drawings.First(d => d.Name == "Object 2");
            Is("back", inner.Length, kept.Embedded!.Content!.Length);

            // What the drawing says of its look, the VML says too.
            kept.Look.Fill = FreeSlate.Xlsx.Styles.StyleColor.FromRgb(0xFFCC00);
            kept.Look.Lined = false;
            Is("a ground of its own", ("#ffcc00", "f"), ((string?)kept.Kept!.Shape!.Element!.Attribute("fillcolor"), (string?)kept.Kept.Shape.Element.Attribute("stroked")));
            sheet.Protect("x");
            Refused<InvalidOperationException>("a protected sheet", () => sheet.AddEmbedded(inner, "a.xlsx", 0, 0));
            Refused<InvalidOperationException>("nor another file there", () => kept.Embedded!.Update(inner));
        }
        using (var package = OpcPackage.Open(path))
        {
            var sheet = Encoding.UTF8.GetString(package.ReadBytes("/xl/worksheets/sheet1.xml"));
            Is("the sheet names it for both versions", (2, 1, 1), (sheet.Split("<oleObject ").Length - 1, sheet.Split("<oleObjects").Length - 1, sheet.Split("dvAspect=\"DVASPECT_ICON\" shapeId=\"1025\" r:id=").Length - 2));
            Is("its parts", "Microsoft_Excel_Worksheet1.xlsx oleObject1.bin oleObject2.bin", string.Join(" ", package.PartNames.Where(n => n.StartsWith("/xl/embeddings/", StringComparison.Ordinal)).Select(n => n[(n.LastIndexOf('/') + 1)..]).Order(StringComparer.Ordinal)));
            Is("their types", ("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "application/vnd.openxmlformats-officedocument.oleObject"), (package.ContentType("/xl/embeddings/Microsoft_Excel_Worksheet1.xlsx"), package.ContentType("/xl/embeddings/oleObject1.bin")));
        }
        using (var book = Workbook.Open(path))
        {
            var note = book.Sheets[0].Drawings[0];
            Is("opened again", ("The note", "note to embed.txt", "other words", true), (note.Name, note.Embedded!.FileName, Words(note.Embedded.Content), note.Embedded.IsIcon));
            Is("the other sheet's", (2, "Excel.Sheet.12"), (book.Sheets[^1].Drawings.Count, book.Sheets[^1].Drawings.First(d => d.Name == "Object 2").Embedded!.ProgramId));
        }
    }

    /// <summary>The forms a part has an embedded file in, and what is no such part.</summary>
    void Forms()
    {
        OleContent Read(byte[] part, string name = "/xl/embeddings/oleObject1.bin", string said = "Dokument") => OleContent.Read(part, name, "application/vnd.openxmlformats-officedocument.oleObject", said);
        string Told(OleContent c) => $"{c.ProgramId} {c.FileName} {Words(c.Data)}";
        Is("the packager's", "Package a b.txt words", Told(Read(OleContent.Pack("a b.txt", "words"u8.ToArray()))));
        Is("a name in any letters", "Package \u4E2D\u6587.txt words", Told(Read(OleContent.Pack("\u4E2D\u6587.txt", "words"u8.ToArray()))));
        Is("no path out of a file", "Package evil.exe words", Told(Read(OleContent.Pack("..\\..\\evil.exe", "words"u8.ToArray()))));
        // An older one ends with the file; its label is no file's name, the path has that.
        var old = new List<byte>();
        old.AddRange([0, 0, 0, 0, 2, 0]);
        old.AddRange("The label\0C:\\folder\\file.dat\0"u8.ToArray());
        old.AddRange([0, 0, 3, 0, 4, 0, 0, 0]);
        old.AddRange("C:\\\0"u8.ToArray());
        old.AddRange([5, 0, 0, 0]);
        old.AddRange("words"u8.ToArray());
        Is("an older one", "Package file.dat words", Told(Read(CompoundFileWriter.Write(("\u0001Ole10Native", old.ToArray())))));
        Is("a part of another form", "Dokument oleObject1.bin words", Told(Read([.. "words"u8])));
        Is("bytes that say only how many they are", "words", Words(Read(CompoundFileWriter.Write(("\u0001Ole10Native", [5, 0, 0, 0, .. "words"u8]))).Data));
        Is("a page", "AcroExch.Document oleObject1.pdf %PDF-1.7", Told(Read(CompoundFileWriter.Write(("CONTENTS", "%PDF-1.7"u8.ToArray())))));
        Is("a class at the root", "Word.Document.8 oleObject1.doc", Told(Read(CompoundFileWriter.Write(new Guid("00020906-0000-0000-C000-000000000046"), ("Any", [1])))with { Data = [] }).Trim());
        Is("a stream that says it", "Excel.Sheet.8 oleObject1.xls", Told(Read(CompoundFileWriter.Write(("Workbook", [1]))) with { Data = [] }).Trim());
        Is("nothing that is known", "Dokument oleObject1.bin", Told(Read(CompoundFileWriter.Write(("Any", [1]))) with { Data = [] }).Trim());
        // Cut off or spoiled anywhere it is read without what is not there.
        var whole = OleContent.Pack("a b.txt", new byte[3000]);
        var read = 0;
        for (var cut = 0; cut < whole.Length; cut += 97)
        {
            Read(whole[..cut]);
            var spoiled = whole.ToArray();
            for (var i = 0; i < 8 && cut + i < spoiled.Length; i++)
                spoiled[cut + i] ^= 0xFF;
            Read(spoiled);
            read++;
        }
        Is("damaged ones are read", whole.Length / 97 + 1, read);
    }

    /// <summary>The controls of Microsoft Forms, made here by the format's words: the corpus has check boxes and option buttons alone.</summary>
    void ActiveX(string folder)
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        var package = book.Package;
        LegacyDrawing.Make(sheet);

        SheetDrawing Add(int id, string type, string persistence, string within, byte[]? data, string says)
        {
            var part = $"/xl/activeX/activeX{id - 1024}.xml";
            var link = SheetParts.Add(package, sheet.Part!, part, Encoding.UTF8.GetBytes($"<ax:ocx ax:classid=\"{{{type}}}\" ax:persistence=\"{persistence}\"{(data != null ? " r:id=\"rId1\"" : "")} xmlns:ax=\"http://schemas.microsoft.com/office/2006/activeX\" xmlns:r=\"{Relationships}\">{within}</ax:ocx>"), Relationships + "/control", "application/vnd.ms-office.activeX+xml");
            if (data != null)
                SheetParts.Add(package, part, part.Replace(".xml", ".bin", StringComparison.Ordinal), [.. new Guid(type).ToByteArray(), .. data], "http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary", "application/vnd.ms-office.activeX");
            var legacy = LegacyDrawing.Of(sheet)!;
            legacy.Add($"<v:shape id=\"Control{id - 1024}\" o:spid=\"_x0000_s{id}\" type=\"#_x0000_t201\" style='position:absolute;margin-left:48pt;margin-top:15pt;width:96pt;height:30pt;z-index:1' stroked=\"f\" o:insetmode=\"auto\"><x:ClientData ObjectType=\"Pict\"><x:SizeWithCells/><x:Anchor>1, 0, {id - 1024}, 0, 3, 0, {id - 1022}, 0</x:Anchor><x:CF>Pict</x:CF></x:ClientData></v:shape>", ControlMarkup.LegacyType, ControlMarkup.LegacyTypeMarkup);
            legacy.Write();
            ControlMarkup.Enter(sheet, "controls", System.Xml.Linq.XElement.Parse($"<control xmlns=\"{sheet.MainNamespace}\" xmlns:r=\"{Relationships}\" shapeId=\"{id}\" r:id=\"{link}\" name=\"Control{id - 1024}\"><controlPr defaultSize=\"0\"{says}><anchor moveWithCells=\"1\"><from><xdr:col xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\">1</xdr:col></from><to/></anchor></controlPr></control>"));
            return sheet.Drawings.First(d => d.ActiveX != null && d.Name == $"Control{id - 1024}");
        }

        // A bar from -5 to 200 at 42, steps of 2 and 20: the bits 5, 6, 7, 11 and 12.
        var bar = Add(1025, "DFD181E0-5E2F-11CE-A449-00AA004A803D", "persistStreamInit", "", Block(1 << 5 | 1 << 6 | 1 << 7 | 1 << 11 | 1 << 12, [-5, 200, 42, 2, 20]), " linkedCell=\"B2\"").ActiveX!;
        Is("a scroll bar", "ScrollBar Forms.ScrollBar.1 42 -5 200 2 20 B2 True", FormattableString.Invariant($"{bar.Kind} {bar.ProgramId} {bar.Value} {bar["Min"]} {bar["Max"]} {bar["SmallChange"]} {bar["LargeChange"]} {bar.LinkedCell} {bar.Enabled}"));
        // One that says nothing has the values the format gives such a control, and one switched off has its bit away.
        var spin = Add(1026, "79176FB0-B7F2-11CE-97EF-00AA006D2776", "persistStreamInit", "", Block(1 << 2, [0x19]), " disabled=\"1\"").ActiveX!;
        Is("a spin button", "SpinButton 0 0 100 1 False", FormattableString.Invariant($"{spin.Kind} {spin.Value} {spin["Min"]} {spin["Max"]} {spin["SmallChange"]} {spin.Enabled}"));
        // A caption of a byte for each letter stands behind the values, the size behind that, and the font of its text, which says nothing here, at the end.
        var button = Add(1027, "D7053240-CE69-11CD-A777-00DD01143C57", "persistStreamInit", "", [.. Block(1 << 3 | 1 << 5 | 1 << 6, [unchecked((int)0x80000005), 3], [.. "Press"u8, 0, 0, 0, 100, 0, 0, 0, 50, 0, 0, 0]), .. Block(0, [])], "").ActiveX!;
        Is("a button", "CommandButton Press 3", FormattableString.Invariant($"{button.Kind} {button.Caption} {button["MousePointer"]}"));
        // By name in the part itself.
        var box = Add(1028, "8BD21D10-EC42-11CE-9E0D-00AA006002F3", "persistPropertyBag", "<ax:ocxPr ax:name=\"Value\" ax:value=\"Some text\"/><ax:ocxPr ax:name=\"VariousPropertyBits\" ax:value=\"746604569\"/>", null, " linkedCell=\"Sheet1!$C$3\"").ActiveX!;
        Is("a text box", "TextBox Some text Sheet1!$C$3 False", $"{box.Kind} {box.Value} {box.LinkedCell} {box.Enabled}");
        // A list with a text of two bytes a letter: the 64 bits of its mask.
        var list = Add(1029, "8BD21D30-EC42-11CE-9E0D-00AA006002F3", "persistStreamInit", "", [.. Wide(1L << 6 | 1L << 14 | 1L << 22, [3, 0, 12, 0, 4, 0, 0, 0], [0xDC, 0, 0x2D, 0x4E]), .. Block(0, [])], " listFillRange=\"A1:A5\"").ActiveX!;
        Is("a list", "ComboBox \u00DC\u4E2D 12 A1:A5", FormattableString.Invariant($"{list.Kind} {list.Value} {list["ListRows"]} {list.InputRange}"));
        var other = Add(1030, "11111111-2222-3333-4444-555555555555", "persistStorage", "", [1, 2, 3], "").ActiveX!;
        Is("of another program", (VbaControlKind.Other, "", "{11111111-2222-3333-4444-555555555555}", 0), (other.Kind, other.ProgramId, other.ClassId, other.PropertyNames.Count));
        // Set by a program, with the cell it is linked to.
        book.History.Begin("set");
        bar.Value = 43;
        box["Text"] = "typed";
        box.Value = "other";
        (button.Caption, button["BackColor"]) = ("Go", 0x00FF00);
        Is("changed", "43 43 other other Go 65280", FormattableString.Invariant($"{bar.Value} {sheet["B2"]} {box.Value} {sheet["C3"]} {button.Caption} {button["BackColor"]}"));
        Refused<InvalidOperationException>("beyond its end", () => bar.Value = 201);
        Refused<InvalidOperationException>("no property of a button", () => button["Min"] = 1);
        Refused<InvalidOperationException>("no control known here", () => other["Caption"] = "x");
        bar.LinkedCell = "$D$4";
        Refused<InvalidOperationException>("no cell", () => bar.LinkedCell = "no such name");
        Is("linked to another", ("$D$4", true), (bar.LinkedCell, sheet["D4"].IsEmpty));
        book.History.Undo();
        Is("undone", "42 True Some text Press B2", FormattableString.Invariant($"{bar.Value} {sheet["B2"].IsEmpty} {box.Value} {button.Caption} {bar.LinkedCell}"));
        // What it is linked to follows edits.
        sheet.InsertRows(1, 1);
        Is("a second row put in", ("B3", "Sheet1!$C$4", "A1:A6"), (bar.LinkedCell, box.LinkedCell, list.InputRange));
        var path = Path.Combine(folder, "activex.xlsx");
        book.Save(path);
        using var saved = Workbook.Open(path);
        Is("kept in the file", 6, saved.Sheets[0].Drawings.Count(d => d.Kind == DrawingKind.ActiveX));
        saved.Sheets[0].Drawings[0].Delete();
        saved.Save(path);
        using var package2 = OpcPackage.Open(path);
        Is("deleted with its parts", (5, 4), (package2.PartNames.Count(n => n.StartsWith("/xl/activeX/activeX", StringComparison.Ordinal) && n.EndsWith(".xml", StringComparison.Ordinal)), package2.PartNames.Count(n => n.EndsWith(".bin", StringComparison.Ordinal) && n.Contains("activeX", StringComparison.Ordinal))));
        // Cut off anywhere it says what is there.
        byte[] data = [.. Block(1 << 3 | 1 << 5, [unchecked((int)0x80000005)], [.. "Press"u8, 0, 0, 0, 100, 0, 0, 0, 50, 0, 0, 0]), .. Block(0, [])];
        var bin = "/xl/activeX/activeX3.bin";
        for (var cut = 0; cut < data.Length; cut++)
        {
            package.Replace(bin, [.. new Guid("D7053240-CE69-11CD-A777-00DD01143C57").ToByteArray(), .. data[..cut]]);
            _ = new ActiveXControl(button.Drawing).Caption;
        }
        Is("one cut off says nothing", ("", VbaControlKind.Other), (button.Caption, button.Kind));

        static byte[] Block(uint mask, int[] values, byte[]? extra = null)
        {
            var bytes = new List<byte> { 0, 2, 0, 0 };
            bytes.AddRange(BitConverter.GetBytes(mask));
            foreach (var value in values)
                bytes.AddRange(BitConverter.GetBytes(value));
            bytes.AddRange(extra ?? []);
            var made = bytes.ToArray();
            BinaryPrimitives.WriteUInt16LittleEndian(made.AsSpan(2), (ushort)(made.Length - 4));
            return made;
        }

        static byte[] Wide(long mask, byte[] values, byte[] extra)
        {
            byte[] made = [0, 2, 0, 0, .. BitConverter.GetBytes(mask), .. values, .. extra];
            BinaryPrimitives.WriteUInt16LittleEndian(made.AsSpan(2), (ushort)(made.Length - 4));
            return made;
        }
    }
}
