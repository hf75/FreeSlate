using System.Globalization;
using System.IO.Compression;
using System.Text;
using FreeSlate;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Styles;

namespace XlsxCheck.Xls.Draw;

/// <summary>
/// Drawings, charts and notes written into .xls files and read again, without Excel: made with the engine and put into the
/// parts by hand; what the format does not have is kept beside the shapes or left out; numbers out of all bounds, groups in
/// groups without end and cut files end in no exception but those of damaged files. What Excel says of such files was asked
/// with `XlsxCheck xlsdraw ask`.
/// </summary>
public sealed class DrawSteps : SmallSteps
{
    public override string Name => "xlsdraw";

    static readonly byte[] Png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==");

    const string Drawing = "xl/drawings/drawing1.xml";

    public override void Run(string folder)
    {
        foreach (var steps in new Action[] { Made, Charts, Notes, Grouped, Diagrams, OnCharts, Losses, Sealed, Odd, Damaged })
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

    /// <summary>The workbook as an .xls file, read again.</summary>
    static Workbook Old(Workbook book) => Workbook.Open(book.ToArray(WorkbookFormat.Excel97));

    /// <summary>A workbook with one of its parts changed.</summary>
    static Workbook With(Workbook book, string part, Func<string, string> change)
    {
        using var file = new MemoryStream();
        file.Write(book.ToArray());
        using (var package = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true))
        {
            var old = package.GetEntry(part)!;
            string text;
            using (var reader = new StreamReader(old.Open(), Encoding.UTF8))
                text = reader.ReadToEnd();
            old.Delete();
            using var writer = new StreamWriter(package.CreateEntry(part).Open(), new UTF8Encoding(false));
            writer.Write(change(text));
        }
        return Workbook.Open(file.ToArray());
    }

    static string Said(SheetDrawing drawing) => string.Create(CultureInfo.InvariantCulture,
        $"{drawing.Kind} {drawing.Name} {drawing.Left:0.#} {drawing.Top:0.#} {drawing.Width:0.#} {drawing.Height:0.#} {drawing.Rotation:0.#} {drawing.Placement}{(drawing.Hidden ? " hidden" : "")}{(drawing.Prints ? "" : " not printed")}{(drawing.Locked ? "" : " unlocked")} [{drawing.Text}] [{drawing.Description}]");

    static Workbook Data()
    {
        var book = Workbook.Create();
        var sheet = book.Sheets[0];
        string[] names = ["", "a", "b", "c", "d", "e"];
        for (var i = 0; i < names.Length; i++)
        {
            sheet.SetValue(i, 0, names[i]);
            for (var column = 0; column < 5; column++)
            {
                if (i == 0)
                    sheet.SetValue(0, column + 1, "S" + (column + 1).ToString(CultureInfo.InvariantCulture));
                else
                    sheet.SetValue(i, column + 1, 10 + i * (column + 2));
            }
        }
        return book;
    }

    void Made()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        var round = sheet.AddShape("roundRect", 12, 15, 90, 45, "Hello\nthere");
        round.Rotation = 30;
        round.Description = "What it shows";
        round.Look.Fill = StyleColor.FromRgb(0x33AA55);
        round.Look.LineColor = StyleColor.FromRgb(0x112233);
        round.Look.LineWidth = 2.25;
        var star = sheet.AddShape("star5", 150, 15, 60, 90);
        star.Rotation = 90;
        star.Placement = DrawingPlacement.Fixed;
        // A shape Excel 97 did not have: something like it is drawn, and the shape itself is kept beside it.
        sheet.AddShape("cloud", 240, 15, 75, 75).Placement = DrawingPlacement.Move;
        sheet.AddTextBox("Words \u4E94 \u00FC", 12, 120, 90, 45).Prints = false;
        sheet.AddLine(300, 150, 150, 120);
        sheet.AddPicture(Png, 330, 120, 48, 36).Locked = false;
        sheet.AddShape("rect", 12, 200, 30, 30).Hidden = true;
        using var old = Old(book);
        var (wanted, got) = (sheet.Drawings.ToList(), old.Sheets[0].Drawings.ToList());
        Is("shapes: how many", wanted.Count, got.Count);
        for (var i = 0; i < Math.Min(wanted.Count, got.Count); i++)
            Is($"shapes: number {i + 1}", Said(wanted[i]), Said(got[i]));
        Is("shapes: fill and line", (round.Look.Fill, round.Look.LineColor, 2.25), (got[0].Look.Fill, got[0].Look.LineColor, got[0].Look.LineWidth));
        Is("shapes: the bytes of a picture", true, got[5].Picture is { } bytes && bytes.AsSpan().SequenceEqual(Png));
        using var again = Old(old);
        Is("shapes: written once more", string.Join('|', got.Select(Said)), string.Join('|', again.Sheets[0].Drawings.Select(Said)));
        Is("shapes: the same bytes every time", true, book.ToArray(WorkbookFormat.Excel97).AsSpan().SequenceEqual(book.ToArray(WorkbookFormat.Excel97)));
    }

    void Charts()
    {
        foreach (var kind in Enum.GetValues<ChartKind>())
        {
            if (kind == ChartKind.Other)
                continue;
            using var book = Data();
            var sheet = book.Sheets[0];
            // Pies show one series, prices have as many as their name says.
            var chart = sheet.AddChart(kind, kind switch
            {
                ChartKind.Pie or ChartKind.PieExploded or ChartKind.Pie3D or ChartKind.Pie3DExploded or ChartKind.PieOfPie or ChartKind.BarOfPie => "A1:B6",
                ChartKind.StockOpenHighLowClose or ChartKind.StockVolumeHighLowClose => "A1:E6",
                ChartKind.StockVolumeOpenHighLowClose => "A1:F6",
                _ => "A1:D6",
            }, "H2:O18");
            chart.Title = "A title";
            using var old = Old(book);
            var got = old.Sheets[0].Drawings.FirstOrDefault()?.Chart;
            // The newer kinds are none of the format: Excel leaves them out, too.
            var newer = kind is ChartKind.Waterfall or ChartKind.Funnel or ChartKind.Treemap or ChartKind.Sunburst or ChartKind.Histogram or ChartKind.Pareto or ChartKind.BoxWhisker or ChartKind.RegionMap;
            static string Of(Chart? chart) => chart == null ? "none" : $"{chart.Kind} [{chart.Title}] {chart.Legend} " + string.Join("; ", chart.Series.Select(s => $"{s.Name}: {s.Values} over {s.Categories}"));
            Is($"charts: {kind}", newer ? "none" : Of(chart), Of(got));
        }
    }

    void Notes()
    {
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        sheet.SetNote("B3", "Somebody:\nlook at this", "Somebody", 120, 60);
        sheet.SetNote("D8", "\u4E94 and \u00FC", "Another");
        sheet.ShowNote(7, 3, true);
        using var old = Old(book);
        Is("notes", string.Join('|', sheet.Notes.Select(n => $"{n.Cell} {n.Text} by {n.Author} {n.Visible}")), string.Join('|', old.Sheets[0].Notes.Select(n => $"{n.Cell} {n.Text} by {n.Author} {n.Visible}")));
    }

    const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    static string Shape(int id, string name, long x, long y, long wide, long high, string prefix = "xdr") =>
        string.Create(CultureInfo.InvariantCulture, $"<{prefix}:sp macro=\"\" textlink=\"\"><{prefix}:nvSpPr><{prefix}:cNvPr id=\"{id}\" name=\"{name}\"/><{prefix}:cNvSpPr/></{prefix}:nvSpPr><{prefix}:spPr><a:xfrm xmlns:a=\"{A}\"><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{wide}\" cy=\"{high}\"/></a:xfrm><a:prstGeom xmlns:a=\"{A}\" prst=\"rect\"><a:avLst/></a:prstGeom></{prefix}:spPr></{prefix}:sp>");

    static string Group(int id, string name, long x, long y, long wide, long high, string shapes) => string.Create(CultureInfo.InvariantCulture,
        $"<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"{id}\" name=\"{name}\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm xmlns:a=\"{A}\"><a:off x=\"{x}\" y=\"{y}\"/><a:ext cx=\"{wide}\" cy=\"{high}\"/><a:chOff x=\"{x}\" y=\"{y}\"/><a:chExt cx=\"{wide}\" cy=\"{high}\"/></a:xfrm></xdr:grpSpPr>{shapes}</xdr:grpSp>");

    /// <summary>The markup of a drawing whose first shape is replaced by another object.</summary>
    static string Instead(string drawing, string markup)
    {
        var (start, end) = (drawing.IndexOf("<xdr:sp ", StringComparison.Ordinal), drawing.LastIndexOf("</xdr:sp>", StringComparison.Ordinal) + "</xdr:sp>".Length);
        if (start < 0)
            start = drawing.IndexOf("<xdr:sp>", StringComparison.Ordinal);
        return start < 0 ? throw new InvalidOperationException("No shape to replace.") : drawing[..start] + markup + drawing[end..];
    }

    static Workbook OneShape()
    {
        var book = Workbook.Create();
        book.Sheets[0].AddShape("rect", 48, 30, 144, 75);
        return book;
    }

    void Grouped()
    {
        using var one = OneShape();
        using var book = With(one, Drawing, d => Instead(d, Group(2, "Both", 609600, 381000, 1828800, 952500, Shape(3, "First", 609600, 381000, 609600, 381000) + Group(5, "Inner", 1219200, 762000, 609600, 381000, Shape(4, "Second", 1219200, 762000, 609600, 381000)))));
        using var old = Old(book);
        Is("a group", string.Join('|', book.Sheets[0].Drawings.Select(Said)), string.Join('|', old.Sheets[0].Drawings.Select(Said)));
        var parts = Text(old, "xl/drawings/drawing1.xml");
        Is("a group: what is in it", "Both, First, Inner, Second", string.Join(", ", new[] { "Both", "First", "Inner", "Second" }.Where(n => parts.Contains($"name=\"{n}\"", StringComparison.Ordinal))));
    }

    /// <summary>SmartArt, which the format does not know: its shapes stand there as a group, and the diagram comes back from the package kept with them.</summary>
    void Diagrams()
    {
        using var made = Workbook.Create("One", "Two");
        var process = made.Sheets[0].AddSmartArt("process1", 30, 15, 300, 150);
        process.Outline = "Draft\n\tText\nPrint";
        made.Sheets[0].AddShape("rect", 12, 200, 30, 30);
        made.Sheets[1].AddSmartArt("cycle2", 10, 10, 200, 200).Outline = "a\nb\nc";
        // A point with a picture, which the diagram's data names by a relationship of its own.
        const string Relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        made.Sheets[1].AddPicture(Png, 252, 12, 48, 36);
        var picture = made.PartNames.First(n => n.StartsWith("/xl/media/", StringComparison.OrdinalIgnoreCase));
        using var file = new MemoryStream();
        file.Write(made.ToArray());
        using (var package = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true))
        {
            void Change(string name, Func<string, string> change)
            {
                var text = "";
                if (package.GetEntry(name) is { } entry)
                {
                    using (var reader = new StreamReader(entry.Open(), Encoding.UTF8))
                        text = reader.ReadToEnd();
                    entry.Delete();
                }
                using var writer = new StreamWriter(package.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(change(text));
            }
            Change("xl/diagrams/data1.xml", text => text.Replace("<dgm:bg />", $"<dgm:bg><a:blipFill xmlns:a=\"{A}\"><a:blip xmlns:r=\"{Relations}\" r:embed=\"rId1\"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></dgm:bg>", StringComparison.Ordinal));
            Change("xl/diagrams/_rels/data1.xml.rels", _ => $"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"{Relations}/image\" Target=\"../media/{picture[(picture.LastIndexOf('/') + 1)..]}\"/></Relationships>");
        }
        using var book = Workbook.Open(file.ToArray());
        static string Points(Workbook of) => string.Join(" / ", of.Sheets.SelectMany(s => s.Drawings).Select(d => $"{Said(d)} {d.SmartArt?.Layout} {d.SmartArt?.Outline.Replace('\n', '|').Replace('\t', '>')}"));
        var bytes = book.ToArray(WorkbookFormat.Excel97);
        using var old = Workbook.Open(bytes);
        Is("diagrams", Points(book), Points(old));
        Is("diagrams: how many", 2, old.Sheets.SelectMany(s => s.Drawings).Count(d => d.SmartArt != null));
        Is("diagrams: the picture of a point", (true, true), (Text(book, "xl/diagrams/data1.xml").Contains("r:embed=\"rId1\"", StringComparison.Ordinal),
            old.PartNames.Any(n => n.Contains("/diagrams/_rels/", StringComparison.OrdinalIgnoreCase) || n.Contains("/diagrams/data1", StringComparison.OrdinalIgnoreCase)) && Text(old, "xl/diagrams/_rels/data1.xml.rels").Contains("image", StringComparison.Ordinal)));
        using var again = Old(old);
        Is("diagrams: written once more", Points(old), Points(again));
        old.Sheets[0].Drawings.First(d => d.SmartArt != null).SmartArt!.Points[0].Text = "Write";
        Is("diagrams: changed", "Write|>Text|Print", old.Sheets[0].Drawings.First(d => d.SmartArt != null).SmartArt!.Outline.Replace('\n', '|').Replace('\t', '>'));

        // Without one of its parts a diagram is the group of its shapes. Its name stands twice in the file, and is not found
        // where it lies across two records: with a longer text the parts before it are of other lengths.
        var name = "drs/diagrams/layout1.xml"u8.ToArray();
        for (var found = 0; found < 2;)
        {
            found = 0;
            for (var at = bytes.AsSpan().IndexOf(name); at >= 0; at = bytes.AsSpan().IndexOf(name))
            {
                bytes[at + name.Length - 1] = (byte)'x';
                found++;
            }
            if (found < 2)
            {
                book.Sheets[0].Drawings.First(d => d.SmartArt != null).SmartArt!.Points[0].Text += " more";
                bytes = book.ToArray(WorkbookFormat.Excel97);
            }
        }
        using var torn = Workbook.Open(bytes);
        Is("diagrams: one with a part missing", "Group, Shape, SmartArt, Picture", string.Join(", ", torn.Sheets.SelectMany(s => s.Drawings).Select(d => d.Kind)));
    }

    static string Text(Workbook book, string part)
    {
        using var package = new ZipArchive(new MemoryStream(book.ToArray(WorkbookFormat.OpenXml)));
        var entry = package.Entries.FirstOrDefault(e => string.Equals(e.FullName, part, StringComparison.OrdinalIgnoreCase));
        if (entry == null)
            return "";
        using var reader = new StreamReader(entry.Open());
        return reader.ReadToEnd();
    }

    void OnCharts()
    {
        using var book = Data();
        book.Sheets[0].AddChart(ChartKind.Column, "A1:C6", "H2:O18");
        using var file = new MemoryStream();
        file.Write(book.ToArray());
        const string Charts = "http://schemas.openxmlformats.org/drawingml/2006/chart", On = "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing",
            Relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        using (var package = new ZipArchive(file, ZipArchiveMode.Update, leaveOpen: true))
        {
            string Read(string name)
            {
                if (package.GetEntry(name) is not { } entry)
                    return "";
                using var reader = new StreamReader(entry.Open());
                return reader.ReadToEnd();
            }
            void Write(string name, string text)
            {
                package.GetEntry(name)?.Delete();
                using var writer = new StreamWriter(package.CreateEntry(name).Open(), new UTF8Encoding(false));
                writer.Write(text);
            }
            Write("xl/charts/chart1.xml", Read("xl/charts/chart1.xml").Replace("</c:chartSpace>", $"<c:userShapes xmlns:r=\"{Relations}\" r:id=\"rIdOn\"/></c:chartSpace>", StringComparison.Ordinal));
            var link = $"<Relationship Id=\"rIdOn\" Type=\"{Relations}/chartUserShapes\" Target=\"../drawings/drawing7.xml\"/></Relationships>";
            var relations = Read("xl/charts/_rels/chart1.xml.rels");
            Write("xl/charts/_rels/chart1.xml.rels", relations.Length > 0 ? relations.Replace("</Relationships>", link, StringComparison.Ordinal)
                : "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + link);
            Write("[Content_Types].xml", Read("[Content_Types].xml").Replace("</Types>", "<Override PartName=\"/xl/drawings/drawing7.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml\"/></Types>", StringComparison.Ordinal));
            Write("xl/drawings/drawing7.xml", $"<c:userShapes xmlns:c=\"{Charts}\" xmlns:cdr=\"{On}\"><cdr:relSizeAnchor><cdr:from><cdr:x>0.25</cdr:x><cdr:y>0.5</cdr:y></cdr:from><cdr:to><cdr:x>0.5</cdr:x><cdr:y>0.75</cdr:y></cdr:to>"
                + Shape(2, "On the chart", 0, 0, 0, 0, "cdr") + "</cdr:relSizeAnchor></c:userShapes>");
        }
        using var with = Workbook.Open(file.ToArray());
        using var old = Old(with);
        Is("a shape on a chart", "On the chart", string.Concat(old.PartNames.Select(p => Text(old, p.TrimStart('/'))).Where(t => t.Contains("chartDrawing", StringComparison.Ordinal) && t.Contains("name=\"On the chart\"", StringComparison.Ordinal)).Select(_ => "On the chart").Take(1)));
    }

    /// <summary>Numbers out of all bounds, groups in groups without end, a name without a part: a file comes out that opens.</summary>
    void Odd()
    {
        using var one = OneShape();
        var deep = Shape(1000, "Deepest", 0, 0, 10, 10);
        for (var i = 0; i < 400; i++)
            deep = Group(1001 + i, "G", 0, 0, 10, 10, deep);
        (string What, string Markup)[] all =
        [
            ("huge sizes", Shape(2, "Huge", long.MaxValue, long.MinValue, long.MaxValue, long.MaxValue)),
            ("no size", Shape(2, "None", 0, 0, 0, 0)),
            ("no numbers", Shape(2, "Words", 0, 0, 0, 0).Replace("cx=\"0\"", "cx=\"wide\"", StringComparison.Ordinal).Replace("x=\"0\"", "x=\"NaN\"", StringComparison.Ordinal)),
            ("groups in groups", deep),
            ("a picture that is not there", $"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id=\"2\" name=\"P\"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:a=\"{A}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:embed=\"rId99\"/></xdr:blipFill><xdr:spPr/></xdr:pic>"),
            ("nothing at all", "<xdr:sp/>"),
        ];
        foreach (var (what, markup) in all)
        {
            string result;
            try
            {
                using var book = With(one, Drawing, d => Instead(d, markup));
                using var old = Old(book);
                result = "opens";
            }
            catch (Exception e)
            {
                result = e.GetType().Name + ": " + e.Message;
            }
            Is("odd: " + what, "opens", result);
        }
    }

    /// <summary>What becomes of drawings and comments is told before the workbook is saved.</summary>
    void Losses()
    {
        using var book = Data();
        var sheet = book.Sheets[0];
        string Told() => string.Join(", ", book.CompatibilityIssues().Select(i => $"{i.Loss} {i.Problem} {string.Join(" ", i.Cells)} {i.Count}"));
        sheet.SetNote("B2", "A note");
        sheet.AddChart(ChartKind.Column, "A1:C6", "H2:O18");
        sheet.AddPicture(Png, 12, 180);
        // The grey of a chart's texts is not in the palette.
        Is("nothing is lost of notes, charts and pictures", "OtherPrograms Colors  1", Told());
        sheet.AddChart(ChartKind.Waterfall, "A1:B6", "H20:O36");
        sheet.AddComment("C3", "Is it so?", "Somebody").Reply("It is.", "Somebody else");
        sheet.AddComment("A70000", "Far down", "Somebody");
        sheet.AddShape("cloud", 12, 90, 90, 45, "Words");
        Is("what the format has not", "Content CellsBeyondSheet A70000 1, Content LaterCharts H20:O36 1, Content CommentThreads C3 1, OtherPrograms Colors  1, OtherPrograms LaterShapes A7:C9 1", Told());
        using var old = Old(book);
        Is("and is not there", "Picture Chart Shape", string.Join(" ", old.Sheets[0].Drawings.Select(d => d.Kind).Order()));
        Is("the words of the comments", "Somebody:\nIs it so?\nSomebody else:\nIt is.", old.Sheets[0].Note(2, 2)?.Text);
    }

    /// <summary>In a file with a password nobody finds what it holds without it.</summary>
    void Sealed()
    {
        using var book = Data();
        var sheet = book.Sheets[0];
        sheet.AddShape("cloud", 12, 90, 90, 45, "Confidential");
        sheet.SetNote("B2", "Confidential");
        sheet.AddChart(ChartKind.Line, "A1:C6", "H2:O18").Title = "Confidential";
        bool Says(byte[] file) => file.AsSpan().IndexOf("Confidential"u8) >= 0 || file.AsSpan().IndexOf(Encoding.Unicode.GetBytes("Confidential")) >= 0;
        var secret = book.ToArray(WorkbookFormat.Excel97, "secret");
        Is("only without a password", (true, false), (Says(book.ToArray(WorkbookFormat.Excel97)), Says(secret)));
        using var opened = Workbook.Open(secret, "secret");
        Is("and it opens with it", "Chart Shape Confidential Confidential",
            string.Join(" ", opened.Sheets[0].Drawings.Select(d => d.Kind).Order()) + " " + opened.Sheets[0].Note(1, 1)?.Text + " " + opened.Sheets[0].Drawings.First(d => d.Chart != null).Chart!.Title);
    }

    /// <summary>Files cut short and with bytes changed are read without a piece or refused as damaged.</summary>
    void Damaged()
    {
        using var book = Data();
        var sheet = book.Sheets[0];
        sheet.AddChart(ChartKind.Line, "A1:C6", "H2:O18").Title = "A title";
        sheet.AddShape("cloud", 12, 120, 90, 45, "Words");
        sheet.AddPicture(Png, 12, 180);
        sheet.SetNote("B2", "A note");
        var file = book.ToArray(WorkbookFormat.Excel97);
        var random = new Random(97);
        var wrong = new SortedSet<string>(StringComparer.Ordinal);
        for (var i = 0; i < 150; i++)
        {
            var bytes = file.ToArray();
            if (i % 5 == 0)
                Array.Resize(ref bytes, random.Next(512, bytes.Length));
            else
            {
                for (var k = 0; k < 1 + i % 7; k++)
                    bytes[random.Next(512, bytes.Length)] = (byte)random.Next(256);
            }
            try
            {
                using var read = Workbook.Open(bytes);
                foreach (var one in read.Sheets)
                    _ = one.Drawings.Select(d => d.Chart?.Series.Count ?? 0).Sum();
            }
            catch (Exception e) when (e is InvalidDataException or FormatException or NotSupportedException)
            {
            }
            catch (Exception e)
            {
                wrong.Add(e.GetType().Name + e.StackTrace?.Split('\n').FirstOrDefault());
            }
        }
        Is("damaged files", "", string.Join("; ", wrong));
    }
}
