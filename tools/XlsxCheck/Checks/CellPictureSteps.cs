using System.IO.Compression;
using FreeSlate;
using FreeSlate.Xlsx;
using XlsxCheck.Make;

namespace XlsxCheck.Checks;

/// <summary>Pictures in cells: put in, described, laid over the cells and back, saved, and fetched by IMAGE; as measured with Excel.</summary>
sealed class CellPictureSteps : SmallSteps
{
    public override string Name => "pictures";

    static readonly byte[] wide = DrawingsExcel.Picture(120, 40, 96), dense = DrawingsExcel.Picture(300, 200, 192), tall = DrawingsExcel.Picture(40, 120, 96);

    static string Kind(Worksheet sheet, string cell) => sheet.RichValue(cell) is { } rich ? $"{rich.Kind} {rich.Picture?.Description}" : sheet[cell].IsEmpty ? "-" : sheet[cell].ToString();

    public override void Run(string folder)
    {
        PutIn();
        Icons();
        Laid();
        Saved();
        Fetched();
    }

    /// <summary>An icon file of bitmaps without file headers: each of a size and a depth, filled with one color, with a hole at the left top where it is asked for.</summary>
    static byte[] Icon(params (int Width, int Height, int Depth, uint Color, bool Hole)[] pictures)
    {
        using var file = new MemoryStream();
        using var writer = new BinaryWriter(file);
        var images = pictures.Select(p =>
        {
            using var image = new MemoryStream();
            using var w = new BinaryWriter(image);
            foreach (var number in (int[])[40, p.Width, 2 * p.Height, 1 | p.Depth << 16, 0, 0, 0, 0, 0, 0])
                w.Write(number);
            for (var i = 0; p.Depth <= 8 && i < 1 << p.Depth; i++)
                w.Write(i == 1 ? p.Color & 0xFFFFFF : 0);
            for (var y = p.Height - 1; y >= 0; y--)
            {
                var row = new byte[(p.Width * p.Depth + 31) / 32 * 4];
                for (var x = 0; x < p.Width; x++)
                {
                    if (p.Depth == 32)
                        BitConverter.GetBytes(x == 0 && y == 0 && p.Hole ? 0 : p.Color).CopyTo(row, x * 4);
                    else if (p.Depth == 24)
                        BitConverter.GetBytes(p.Color).AsSpan(0, 3).CopyTo(row.AsSpan(x * 3));
                    else
                        row[x * p.Depth / 8] |= (byte)(1 << 8 - p.Depth - x * p.Depth % 8);
                }
                w.Write(row);
            }
            for (var y = p.Height - 1; y >= 0; y--)
            {
                var mask = new byte[(p.Width + 31) / 32 * 4];
                if (y == 0 && p.Hole)
                    mask[0] = 0x80;
                w.Write(mask);
            }
            return image.ToArray();
        }).ToList();
        foreach (var number in (ushort[])[0, 1, (ushort)images.Count])
            writer.Write(number);
        var at = 6 + 16 * images.Count;
        for (var i = 0; i < images.Count; at += images[i++].Length)
        {
            writer.Write([(byte)pictures[i].Width, (byte)pictures[i].Height, 0, 0, 1, 0, (byte)pictures[i].Depth, 0]);
            writer.Write(images[i].Length);
            writer.Write(at);
        }
        images.ForEach(writer.Write);
        return file.ToArray();
    }

    /// <summary>Icon files: the largest picture of the most colors, its holes, and files that are none.</summary>
    void Icons()
    {
        foreach (var depth in (int[])[1, 4, 8, 24, 32])
        {
            var icon = Icon((8, 8, 1, 0, false), (35, 20, depth, 0xFFC08040, true), (35, 20, 1, 0xFFFFFF, false), (16, 16, 32, 0xFF00FF00, false));
            using var book = Workbook.Create("Sheet1");
            var sheet = book.Sheets[0];
            sheet.InsertPictureInCell("A1", icon);
            var picture = sheet.RichValue("A1")!.Picture!;
            using var shown = SkiaSharp.SKBitmap.Decode(picture.Data);
            Is($"an icon of {depth} bits", ((35.0, 20.0), "0 C08040 C08040"), (picture.Size, $"{shown.GetPixel(0, 0).Alpha} {shown.GetPixel(1, 0).ToString()[3..].ToUpperInvariant()} {shown.GetPixel(34, 19).ToString()[3..].ToUpperInvariant()}"));
        }
        var whole = Icon((4, 4, 32, 0xFF102030, false));
        using var other = Workbook.Create("Sheet1");
        for (var length = 0; length < whole.Length - 20; length += 7)
        {
            try
            {
                other.Sheets[0].InsertPictureInCell("A1", whole[..length]);
            }
            catch (ArgumentException)
            {
                continue;
            }
        }
        Is("icons that are cut off", true, true);
        var lying = (byte[])whole.Clone();
        BitConverter.GetBytes(0x7FFFFFFF).CopyTo(lying, 22 + 4);
        Refused<ArgumentException>("an icon with a size it has not", () => other.Sheets[0].InsertPictureInCell("A1", lying));
    }

    void PutIn()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        sheet["A1"] = 5;
        sheet.Merge("C1:D2");
        sheet.InsertPictureInCell("A1", wide, "A wide one");
        sheet.InsertPictureInCell("D2", tall);
        Is("a picture for what the cell held", "Picture A wide one", Kind(sheet, "A1"));
        Is("merged cells take it in the first", "Picture |-", Kind(sheet, "C1") + "|" + Kind(sheet, "D2"));
        Is("the cell shows no text", "", sheet.Text("A1"));
        Is("to other programs it is an error", CellError.Value, sheet["A1"].Error);
        Is("the entry line says its text", "A wide one|Picture", sheet.EntryText("A1") + "|" + sheet.EntryText("C1"));
        Is("its size", (120.0, 40.0), sheet.RichValue("A1")!.Picture!.Size);
        sheet.SetPictureDescription("A1", "Changed");
        Is("described anew", "Picture Changed", Kind(sheet, "A1"));
        Refused<InvalidOperationException>("a text for a cell without a picture", () => sheet.SetPictureDescription("B1", "x"));
        Refused<ArgumentException>("bytes that are no picture", () => sheet.InsertPictureInCell("B1", [1, 2, 3]));
        sheet.SetFormula("B1", "=A1");
        book.Recalculate();
        Is("passed on by a formula", "Picture Changed", Kind(sheet, "B1"));
        Refused<InvalidOperationException>("a text for a formula's picture", () => sheet.SetPictureDescription("B1", "x"));
        sheet.CopyCells("A1", "A2");
        sheet.FillDown("A2:A3");
        Is("copied and filled", "Picture Changed|Picture Changed", Kind(sheet, "A2") + "|" + Kind(sheet, "A3"));
        book.History.Begin("Picture");
        sheet.InsertPictureInCell("A1", tall, "Tall");
        book.History.Begin("Text");
        sheet.SetPictureDescription("A2", "Second");
        book.History.Undo();
        book.History.Undo();
        Is("undone", "Picture Changed|Picture Changed", Kind(sheet, "A1") + "|" + Kind(sheet, "A2"));
        sheet.Protect();
        Refused<InvalidOperationException>("a locked cell", () => sheet.InsertPictureInCell("F1", wide));
    }

    void Laid()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        sheet.InsertPictureInCell("B2", wide, "First");
        sheet.InsertPictureInCell("B4", dense, "Second");
        sheet.InsertPictureInCell("C3", tall);
        sheet["C4"] = "text";
        var laid = sheet.PlacePicturesOverCells("B2:C5");
        Is("so many objects", 3, laid.Count);
        Is("in the sizes of the files", "90x30 112.5x75 30x90", string.Join(' ', laid.Select(d => string.Create(System.Globalization.CultureInfo.InvariantCulture, $"{Math.Round(d.Width, 1)}x{Math.Round(d.Height, 1)}"))));
        // The corner of B2 is at 48 and 15 points; the second of a column stands 150,000 EMU further.
        Is("their places", "48,15 59.8,26.8 96,15", string.Join(' ', laid.Select(d => string.Create(System.Globalization.CultureInfo.InvariantCulture, $"{Math.Round(d.Left, 1)},{Math.Round(d.Top, 1)}"))));
        Is("their texts", "First|Second|", string.Join('|', laid.Select(d => d.Description)));
        Is("the cells are empty, the text stays", "-|-|-|text", Kind(sheet, "B2") + "|" + Kind(sheet, "B4") + "|" + Kind(sheet, "C3") + "|" + Kind(sheet, "C4"));
        Is("back into the cell below its corner", "B2", sheet.PlacePictureInCell(laid[0])?.ToString());
        Is("with its text", "Picture First", Kind(sheet, "B2"));
        Is("the object is gone", 2, sheet.Drawings.Count);
        var shape = sheet.AddShape("rect", 0, 0, 20, 20);
        Is("a shape that is no picture", null, sheet.PlacePictureInCell(shape));
        Is("stays", 3, sheet.Drawings.Count);

        // As a reference: the picture stays in the cell, and the object follows the cell.
        var referring = sheet.PlacePicturesOverCells("B2", asReference: true);
        Is("the picture stays", "Picture First", Kind(sheet, "B2"));
        string Reference() => new StreamReader(new ZipArchive(new MemoryStream(book.ToArray())).GetEntry("xl/drawings/drawing1.xml")!.Open()).ReadToEnd() is var xml
            && xml.IndexOf("formula=\"", StringComparison.Ordinal) is >= 0 and var at ? xml[(at + 9)..xml.IndexOf('"', at + 9)] : "none";
        Is("the object names the cell", "Sheet1!B2", Reference());
        sheet.InsertRows(0, 2);
        Is("and follows it", "Sheet1!B4", Reference());
        book.RenameSheet(sheet, "Two words");
        Is("also when the sheet is named anew", "'Two words'!B4", Reference());
        Is("one object", 1, referring.Count);

        using var other = Workbook.Create("Sheet1");
        other.Sheets[0]["A1"] = RichValue.FromWeb("https://example.invalid/a.png");
        Refused<InvalidOperationException>("a picture nobody fetched", () => other.Sheets[0].PlacePicturesOverCells("A1"));
    }

    void Saved()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        sheet.InsertPictureInCell("A1", wide, "One");
        sheet.InsertPictureInCell("A2", wide, "Another");
        sheet.InsertPictureInCell("A3", tall);
        sheet["B1"] = RichValue.FromWeb("https://example.invalid/tall.png", tall, "Web", PictureSizing.Fill);
        sheet["B2"] = RichValue.FromWeb("https://example.invalid/none.png");
        sheet["B3"] = RichValue.FromWeb("https://example.invalid/tall.png", tall, "Again", PictureSizing.Custom, 30, 20);
        var bytes = book.ToArray();
        using (var zip = new ZipArchive(new MemoryStream(bytes)))
        {
            Is("a file is kept once", 2, zip.Entries.Count(e => e.FullName.StartsWith("xl/media/", StringComparison.Ordinal)));
            foreach (var part in new[] { "rdrichvalue.xml", "rdrichvaluestructure.xml", "rdRichValueTypes.xml", "richValueRel.xml", "rdRichValueWebImage.xml" })
                Is(part, true, zip.Entries.Any(e => e.FullName == "xl/richData/" + part));
        }
        using var again = Workbook.Open(bytes);
        var read = again.Sheets[0];
        Is("read again", "Picture One|Picture Another|Picture |WebPicture Web|WebPicture |WebPicture Again", string.Join('|', new[] { "A1", "A2", "A3", "B1", "B2", "B3" }.Select(c => Kind(read, c))));
        Is("the file as it was", true, read.RichValue("A2")!.Picture!.Data.AsSpan().SequenceEqual(wide));
        Is("the picture of the web too", true, read.RichValue("B1")!.Picture!.Data.AsSpan().SequenceEqual(tall));
        Is("one that is not there", null, read.RichValue("B2")!.Picture!.Data);
        var picture = read.RichValue("B3")!.Picture!;
        Is("its address, sizing and size", ("https://example.invalid/tall.png", PictureSizing.Custom, 30.0, 20.0), (picture.Address, picture.Sizing, picture.Height, picture.Width));
        // Another cell changed, all of it stays as it was.
        read["D1"] = 5;
        using var third = Workbook.Open(again.ToArray());
        Is("after a change elsewhere", "Picture One|WebPicture Again", Kind(third.Sheets[0], "A1") + "|" + Kind(third.Sheets[0], "B3"));
        third.Sheets[0].ClearCells("A1:B3");
        third.Sheets[0].InsertPictureInCell("A1", dense);
        using var fourth = Workbook.Open(third.ToArray());
        Is("a new one after the old were cleared", true, fourth.Sheets[0].RichValue("A1")!.Picture!.Data.AsSpan().SequenceEqual(dense));
    }

    void Fetched()
    {
        using var book = Workbook.Create("Sheet1");
        var sheet = book.Sheets[0];
        string[] formulas =
        [
            "=IMAGE(\"https://example.invalid/tall.png\")", "=IMAGE(\"https://example.invalid/tall.png\",\"Tall\",3,30,20)", "=IMAGE(\"https://example.invalid/none.png\")",
            "=IMAGE(\"https://example.invalid/later.png\")", "=IMAGE(\"http://example.invalid/tall.png\")", "=IMAGE(\"tall.png\")", "=IMAGE(\"https://example.invalid/tall.png\",\"\",3)",
        ];
        for (var i = 0; i < formulas.Length; i++)
            sheet.SetFormula(i, 0, formulas[i]);
        string All() => string.Join('|', formulas.Select((_, i) => sheet.RichValue(i, 0) is { Picture: { } picture } ? $"{picture.Description} {picture.Size.Width}x{picture.Size.Height} {picture.Sizing} {picture.Width}x{picture.Height}".Trim(' ', 'x') : sheet[i, 0].ToString()));
        book.Recalculate();
        Is("without a source", "#CONNECT!|#CONNECT!|#CONNECT!|#CONNECT!|#BLOCKED!|#VALUE!|#VALUE!", All());
        var asked = new List<string>();
        byte[]? later = null;
        book.PictureSource = address =>
        {
            asked.Add(address[(address.LastIndexOf('/') + 1)..]);
            return address.EndsWith("tall.png", StringComparison.Ordinal) ? tall : address.EndsWith("later.png", StringComparison.Ordinal) ? later : [];
        };
        book.Recalculate();
        Is("with one", "40x120 Fit|Tall 40x120 Custom 20x30|#VALUE!|#BUSY!|#BLOCKED!|#VALUE!|#VALUE!", All());
        Is("each address asked for once", "later.png none.png tall.png", string.Join(' ', asked.Order(StringComparer.Ordinal)));
        later = wide;
        asked.Clear();
        book.Recalculate();
        Is("what was not there is asked for again", "later.png", string.Join(' ', asked));
        Is("and shown", "120x40 Fit", All().Split('|')[3]);
        // A file with the results keeps the pictures: they show without a source.
        using var again = Workbook.Open(book.ToArray());
        again.Sheets[0].SetFormula(8, 0, "=IMAGE(\"https://example.invalid/later.png\",\"Kept\")");
        again.Recalculate();
        Is("kept in the file", "WebPicture Kept", Kind(again.Sheets[0], "A9"));
    }
}
