using System.Globalization;
using System.Text;
using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;
using FreeSlate.Xlsx.Editing;
using FreeSlate.Xlsx.Objects;
using FreeSlate.Xlsx.Printing;

namespace XlsxCheck.Edits;

/// <summary>
/// Handwriting on sheets and lines for somebody to sign on: what is made of them, what becomes of them with their sheets,
/// and that all of it can be undone. Excel's names, sizes and places; how both are drawn was held against pictures of its window.
/// </summary>
public sealed class InkSteps : SmallSteps
{
    public override string Name => "ink";

    static string Where(SheetDrawing d) => FormattableString.Invariant($"{Math.Round(d.Left, 2)},{Math.Round(d.Top, 2)} {Math.Round(d.Width, 2)}x{Math.Round(d.Height, 2)}");

    static int Items(Worksheet sheet) => new SheetWindow(sheet, 1200, 700).Paint().Items.Count;

    /// <summary>Strokes in thousandths of a centimeter, with a pen of a width in centimeters.</summary>
    static byte[] Strokes(double width, params string[] traces)
    {
        var channels = string.Concat(new[] { "X", "Y" }.Select(c => $"<channel name=\"{c}\" type=\"integer\" units=\"cm\"/>"));
        var resolutions = string.Concat(new[] { "X", "Y" }.Select(c => $"<channelProperty channel=\"{c}\" name=\"resolution\" value=\"1000\" units=\"1/cm\"/>"));
        return Encoding.UTF8.GetBytes($"<ink xmlns=\"http://www.w3.org/2003/InkML\"><definitions><context xml:id=\"c\"><inkSource xml:id=\"s\"><traceFormat>{channels}</traceFormat><channelProperties>{resolutions}</channelProperties></inkSource></context>"
            + $"<brush xml:id=\"b\"><brushProperty name=\"width\" value=\"{width.ToString(CultureInfo.InvariantCulture)}\" units=\"cm\"/><brushProperty name=\"color\" value=\"#E71224\"/></brush></definitions>"
            + string.Concat(traces.Select(t => $"<trace contextRef=\"#c\" brushRef=\"#b\">{t}</trace>")) + "</ink>");
    }

    public override void Run(string folder)
    {
        Ink(folder);
        Signatures(folder);
    }

    void Ink(string folder)
    {
        var path = Path.Combine(folder, "ink.xlsx");
        // 2.54 cm across and half as much down, with a pen of 1.27 mm.
        var strokes = Strokes(0.127, "0 0,1270 1270,2540 0");
        using (var book = Workbook.Create("Sheet1", "Sheet2"))
        {
            var sheet = book.Sheets[0];
            Refused<ArgumentException>("bytes that are no XML", () => sheet.AddInk("words"u8.ToArray(), 0, 0));
            Refused<ArgumentException>("another XML", () => sheet.AddInk("<a/>"u8.ToArray(), 0, 0));
            Refused<ArgumentException>("no stroke", () => sheet.AddInk(Strokes(0.1), 0, 0));
            Is("nothing was made", (0, false), (sheet.Drawings.Count, book.Package.PartNames.Any(n => n.Contains("/ink/", StringComparison.Ordinal))));

            var empty = Items(sheet);
            book.History.Begin("draw");
            var ink = sheet.AddInk(strokes, 60, 30);
            Is("as large as it was written", ("Ink 1", DrawingKind.Ink, "60,30 75.6x39.6", DrawingPlacement.Move), (ink.Name, ink.Kind, Where(ink), ink.Placement));
            Is("its strokes", (true, true), (ink.Ink!.AsSpan().SequenceEqual(strokes), Items(sheet) > empty));
            Is("the picture of older versions", (true, true), (ink.Picture is [1, 0, 0, 0, ..], ink.Embedded == null && ink.Signature == null));
            Is("the mouse meets it", "Ink 1", new SheetWindow(sheet, 1200, 700).HitTest(150, 60).Drawing?.Name);

            XElement Older() => sheet.Workbook.Parts.Read(sheet.DrawingPart!).Descendants().First(e => e.Name.LocalName == "Fallback").Elements().First();
            ink.Name = "My hand";
            ink.Description = "A corner";
            ink.Macro = "Go";
            ink.Left = 80;
            ink.Rotation = 90;
            Is("changed", ("My hand", "A corner", "Go", 90.0, "80,30 75.6x39.6"), (ink.Name, ink.Description, ink.Macro, ink.Rotation, Where(ink)));
            Is("so is the older versions' picture", ("My hand", "A corner", "5400000"), ((string?)Older().Descendants().First(e => e.Name.LocalName == "cNvPr").Attribute("name"),
                (string?)Older().Descendants().First(e => e.Name.LocalName == "cNvPr").Attribute("descr"), (string?)Older().Descendants().First(e => e.Name.LocalName == "xfrm").Attribute("rot")));
            ink.Rotation = 0;
            sheet.InsertRows(0, 2);
            Is("rows put in", "80,60 75.6x39.6", Where(ink));

            // In a group Excel reads it by its newer name only.
            var shape = sheet.AddShape("rect", 200, 60, 40, 40);
            var group = sheet.Group(ink, shape);
            string Ink() => sheet.Workbook.Parts.Read(sheet.DrawingPart!).Descendants().Where(e => e.Name.LocalName == "contentPart").Select(e => e.Name.Namespace == DrawingInk.Xdr14 ? "newer" : "own").Single();
            Is("in a group", (DrawingKind.Ink, "80,60 75.6x39.6", "newer", true), (group.Members[0].Kind, Where(group.Members[0]), Ink(), group.Members[0].Ink!.AsSpan().SequenceEqual(strokes)));
            Is("drawn in it", true, Items(sheet) > empty);
            var apart = group.Ungroup();
            ink = apart.First(d => d.Kind == DrawingKind.Ink);
            Is("taken apart", ("My hand", "own", "80,60 75.6x39.6"), (ink.Name, Ink(), Where(ink)));

            // A copy of the sheet has ink of its own, that of a deleted one goes.
            var copy = book.CopySheet(sheet);
            var parts = book.Package.PartNames.Count(n => n.Contains("/ink/", StringComparison.Ordinal));
            Is("a copied sheet", (2, 2, "My hand"), (copy.Drawings.Count, parts, copy.Drawings.First(d => d.Kind == DrawingKind.Ink).Name));
            book.History.Begin("delete");
            ink.Delete();
            Is("deleted", (1, 1), (sheet.Drawings.Count, book.Package.PartNames.Count(n => n.Contains("/ink/", StringComparison.Ordinal))));
            book.History.Undo();
            ink = sheet.Drawings.First(d => d.Kind == DrawingKind.Ink);
            Is("back", (2, true), (sheet.Drawings.Count, ink.Ink!.AsSpan().SequenceEqual(strokes)));
            Refused<InvalidOperationException>("a protected sheet", () => { copy.Protect("x"); copy.AddInk(strokes, 0, 0); });
            book.Save(path);
        }
        using (var package = OpcPackage.Open(path))
        {
            Is("its type", "application/inkml+xml", package.ContentType(package.PartNames.First(n => n.Contains("/ink/", StringComparison.Ordinal))));
            Is("its relationship", true, package.Relationships("/xl/drawings/drawing1.xml").Any(r => r.Is("customXml") && r.Target.StartsWith("/xl/ink/", StringComparison.Ordinal)));
        }
        using (var book = Workbook.Open(path))
        {
            var ink = book.Sheets[0].Drawings.First(d => d.Kind == DrawingKind.Ink);
            Is("opened again", ("My hand", "Go", "80,60 75.6x39.6", true), (ink.Name, ink.Macro, Where(ink), ink.Ink!.AsSpan().SequenceEqual(strokes)));
        }
        // A part that is no ink leaves the picture for older versions.
        var broken = Path.Combine(folder, "broken.xlsx");
        File.Copy(path, broken);
        using (var package = OpcPackage.Open(broken))
        {
            package.Replace(package.PartNames.First(n => n.Contains("/ink/", StringComparison.Ordinal)), "<no-ink"u8.ToArray());
            File.WriteAllBytes(broken + "2", Written(package));
        }
        using (var book = Workbook.Open(broken + "2"))
        {
            var drawings = book.Sheets[0].Drawings;
            Is("ink that cannot be read", (2, null, true), (drawings.Count, drawings.FirstOrDefault(d => d.Kind == DrawingKind.Ink)?.Ink, Items(book.Sheets[0]) > 0));
        }
    }

    static byte[] Written(OpcPackage package)
    {
        var stream = new MemoryStream();
        package.Save(stream);
        return stream.ToArray();
    }

    void Signatures(string folder)
    {
        var path = Path.Combine(folder, "signature.xlsx");
        Guid id;
        using (var book = Workbook.Create("Sheet1"))
        {
            book.Culture = Culture.DeDE;
            var sheet = book.Sheets[0];
            var empty = Items(sheet);
            book.History.Begin("line");
            var line = sheet.AddSignatureLine("A. Person", 60, 30);
            Is("a line to sign on", ("Picture 1", DrawingKind.Picture, "60,30 192x96", DrawingPlacement.Move, "Microsoft Office-Signaturzeile..."), (line.Name, line.Kind, Where(line), line.Placement, line.Description));
            Is("Office has it signed", (Guid.Empty, true, "A. Person", "", true, false), (line.Signature!.Provider, line.Signature.Id != Guid.Empty, line.Signature.Signer, line.Signature.SignerTitle, line.Signature.ShowsDate, line.Signature.AllowsComments));
            Is("it is painted", (true, "Picture 1"), (Items(sheet) > empty, new SheetWindow(sheet, 1200, 700).HitTest(200, 100).Drawing?.Name));
            id = line.Signature.Id;
            var drawn = line.Picture!;
            book.History.Begin("setup");
            var signature = line.Signature;
            (signature.SignerTitle, signature.SignerEmail, signature.Instructions, signature.AllowsComments, signature.ShowsDate) = ("Head of \"tests\" & more", "person@example.com", "Read it first.", true, false);
            Is("set up", ("Head of \"tests\" & more", "person@example.com", "Read it first.", true, false), (signature.SignerTitle, signature.SignerEmail, signature.Instructions, signature.AllowsComments, signature.ShowsDate));
            Is("its picture says so", false, line.Picture!.AsSpan().SequenceEqual(drawn));
            book.History.Undo();
            Is("undone", ("", true, true), (line.Signature!.SignerTitle, line.Signature.ShowsDate, line.Picture!.AsSpan().SequenceEqual(drawn)));
            book.History.Redo();
            line.Left = 120;
            sheet.InsertRows(0, 1);
            Is("moved", ("120,45 192x96", "Head of \"tests\" & more"), (Where(line), line.Signature!.SignerTitle));
            var second = sheet.AddSignatureLine("B. Person", 60, 200);
            Is("another", (2, true, "Picture 2"), (sheet.Drawings.Count, second.Signature!.Id != id, second.Name));
            var copy = book.CopySheet(sheet);
            Is("a copied sheet", (2, "B. Person"), (copy.Drawings.Count, copy.Drawings[1].Signature!.Signer));
            var pictures = book.Package.PartNames.Count(n => n.StartsWith("/xl/media/", StringComparison.Ordinal));
            book.History.Begin("delete");
            copy.Drawings[1].Delete();
            second.Delete();
            Is("deleted with its picture", (1, 1, pictures - 1), (sheet.Drawings.Count, copy.Drawings.Count, book.Package.PartNames.Count(n => n.StartsWith("/xl/media/", StringComparison.Ordinal))));
            book.History.Undo();
            Is("back", (2, "B. Person"), (sheet.Drawings.Count, sheet.Drawings[1].Signature!.Signer));
            book.History.Redo();
            Is("no line", null, sheet.AddShape("rect", 0, 300, 40, 40).Signature);
            sheet.Protect("x");
            Refused<InvalidOperationException>("a protected sheet", () => sheet.AddSignatureLine("C", 0, 0));
            Refused<InvalidOperationException>("nor another person there", () => line.Signature!.Signer = "C");
            book.Save(path);
        }
        using (var book = Workbook.Open(path))
        {
            book.Culture = Culture.DeDE;
            var line = book.Sheets[0].Drawings.First(d => d.Signature != null);
            Is("opened again", ("120,45 192x96", "A. Person", "Head of \"tests\" & more", id), (Where(line), line.Signature!.Signer, line.Signature.SignerTitle, line.Signature.Id));
        }
    }
}
