using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

/// <summary>Pictures of headers and footers put in, changed, kept in files and taken out again (what Excel says of the same see vbaexcel3/26-headerpictures).</summary>
sealed class HeaderPictureSteps : SmallSteps
{
    public override string Name => "headerpictures";

    static string Told(HeaderPicture? picture) => picture == null ? "none"
        : FormattableString.Invariant($"{picture.Name} {picture.Width} x {picture.Height} {picture.Colors} {Math.Round(picture.Brightness, 2)} {Math.Round(picture.Contrast, 2)} cut {Math.Round(picture.Crop.Left, 2)} {Math.Round(picture.Crop.Top, 2)} {Math.Round(picture.Crop.Right, 2)} {Math.Round(picture.Crop.Bottom, 2)}");

    public override void Run(string folder)
    {
        var field = File.ReadAllBytes(Path.Combine(Repo.Corpus, "questions/dialogs/_field.bmp"));
        var sign = File.ReadAllBytes(Path.Combine(Repo.Corpus, "questions/dialogs/_sign.bmp"));
        using var book = Workbook.Create("Data");
        var sheet = book.Sheets[0];
        sheet[0, 0] = "Head";
        Is("at first", "none", Told(sheet.HeaderPicture(HeaderFooterPlace.LeftHeader)));
        var left = sheet.SetHeaderPicture(HeaderFooterPlace.LeftHeader, field, name: "field");
        sheet.PageSetup = sheet.PageSetup with { Header = new PageText("&G", "", ""), Footer = new PageText("", "", "x&G") };
        left.Width = 72;
        Is("wider", "field 72 x 48 Own 0.5 0.5 cut 0 0 0 0", Told(left));
        left.Crop = (3, 0, 0, 2);
        Is("cut", "field 66 x 44.25 Own 0.5 0.5 cut 3 0 0 2", Told(left));
        (left.Brightness, left.Contrast) = (0.7, 0.75);
        Is("brighter", "field 66 x 44.25 Own 0.7 0.75 cut 3 0 0 2", Told(left));
        var right = sheet.SetHeaderPicture(HeaderFooterPlace.RightFooter, sign, name: "sign");
        right.Colors = PictureColors.Washout;
        var even = sheet.SetHeaderPicture(HeaderFooterPlace.CenterHeader, sign, HeaderFooterPages.Even);
        even.KeepsProportions = false;
        even.Height = 30;
        foreach (var (kind, bytes) in new[] { ("xlsx", book.ToArray()), ("xlsb", book.ToArray(WorkbookFormat.Binary)), ("xls", book.ToArray(WorkbookFormat.Excel97)) })
        {
            using var again = Workbook.Open(bytes);
            var there = again.Sheets[0];
            Is(kind + " left", "field 66 x 44.25 Own 0.7 0.75 cut 3 0 0 2", Told(there.HeaderPicture(HeaderFooterPlace.LeftHeader)));
            Is(kind + " right", "sign 12 x 12 Washout 0.85 0.15 cut 0 0 0 0", Told(there.HeaderPicture(HeaderFooterPlace.RightFooter)));
            Is(kind + " even", " 12 x 30 Own 0.5 0.5 cut 0 0 0 0", Told(there.HeaderPicture(HeaderFooterPlace.CenterHeader, HeaderFooterPages.Even)));
            // An .xls holds a bitmap packed, as Excel does.
            Is(kind + " bytes", kind == "xls" ? "PNG" : "BM", kind == "xls" ? System.Text.Encoding.ASCII.GetString(there.HeaderPicture(HeaderFooterPlace.LeftHeader)!.ToArray(), 1, 3)
                : System.Text.Encoding.ASCII.GetString(there.HeaderPicture(HeaderFooterPlace.LeftHeader)!.ToArray(), 0, 2));
            there.HeaderPicture(HeaderFooterPlace.LeftHeader)!.Delete();
            there.HeaderPicture(HeaderFooterPlace.RightFooter)!.Delete();
            Is(kind + " one left", "none", Told(there.HeaderPicture(HeaderFooterPlace.LeftHeader)));
            Is(kind + " other", " 12 x 30 Own 0.5 0.5 cut 0 0 0 0", Told(there.HeaderPicture(HeaderFooterPlace.CenterHeader, HeaderFooterPages.Even)));
            there.HeaderPicture(HeaderFooterPlace.CenterHeader, HeaderFooterPages.Even)!.Delete();
            using var last = Workbook.Open(again.ToArray());
            Is(kind + " all gone", "none", Told(last.Sheets[0].HeaderPicture(HeaderFooterPlace.CenterHeader, HeaderFooterPages.Even)));
        }
        book.History.Begin("Lower");
        even.Height = 15;
        Is("lower", 15.0, even.Height);
        book.History.Undo();
        Is("undone", 30.0, even.Height);
        book.History.Begin("Away");
        left.Delete();
        Is("away", "none", Told(sheet.HeaderPicture(HeaderFooterPlace.LeftHeader)));
        book.History.Undo();
        Is("back", "field 66 x 44.25 Own 0.7 0.75 cut 3 0 0 2", Told(sheet.HeaderPicture(HeaderFooterPlace.LeftHeader)));
        Refused<ArgumentOutOfRangeException>("too bright", () => left.Brightness = 1.5);
        Refused<ArgumentOutOfRangeException>("all cut off", () => left.Crop = (36, 0, 0, 0));
        Refused<ArgumentException>("no picture", () => sheet.SetHeaderPicture(HeaderFooterPlace.LeftHeader, [1, 2, 3]));
    }
}
