using System.Xml.Linq;
using FreeSlate;
using FreeSlate.Opc;
using FreeSlate.Xlsx;

namespace XlsxCheck.Checks;

// The passwords of protected sheets and workbooks.
public sealed partial class OdsCarriedSteps
{
    /// <summary>What a password does to a protection: taken away without one, with a wrong one, with the right one.</summary>
    static string Opened(Action<string?> unprotect, string right)
    {
        string Tried(string? password)
        {
            try
            {
                unprotect(password);
                return "done";
            }
            catch (PasswordException e)
            {
                return e.WrongPassword ? "wrong" : "asked";
            }
        }
        return $"{Tried(null)} {Tried(right + "x")} {Tried(right)}";
    }

    /// <summary>The attributes of an element that say its protection.</summary>
    static string Guarded(byte[] file, string element) => string.Join(' ', Part(file, "content.xml").Descendants().First(e => e.Name.LocalName == element).Attributes()
        .Where(a => a.Name.LocalName.Contains("protect", StringComparison.Ordinal)).Select(a => a.Value.Replace("http://", "", StringComparison.Ordinal)));

    void Keys()
    {
        // The keys of "wörd1" and "1234" as LibreOffice 26.8 writes them (SHA-1 of the letters in UTF-16, or of Excel's short hash), and as the standard has them (of the letters in UTF-8).
        const string Sha1 = "http://www.w3.org/2000/09/xmldsig#sha1", Short = "table:protection-key=\"ibbcz2WONDGApdl1540bfATbEDc=\" table:protection-key-digest-algorithm=\"http://docs.oasis-open.org/office/ns/table/legacy-hash-excel\" "
            + "loext:protection-key-digest-algorithm-2=\"" + Sha1 + "\"";
        const string Told = "true ibbcz2WONDGApdl1540bfATbEDc= docs.oasis-open.org/office/ns/table/legacy-hash-excel www.w3.org/2000/09/xmldsig#sha1";
        static byte[] Protected(string key) => Changed(Book(Row(Number(1))), "content.xml", ("<table:table table:name=\"S\"", $"<table:table table:name=\"S\" table:protected=\"true\" {key}"));
        foreach (var (name, key, password) in new[]
        {
            ("LibreOffice's", $"table:protection-key=\"YKDnKBgAEnhtbHdzSDi3TbGpgls=\" table:protection-key-digest-algorithm=\"{Sha1}\"", "w\u00F6rd1"),
            ("the standard's", "table:protection-key=\"pMD1XPdtqRoing0ETPGP7LOWo1Y=\"", "w\u00F6rd1"),
            ("the standard's longer one", "table:protection-key=\"xkgrfbFo6AaObWwhSmpXRTglu03a6W045Mx4uCsAb5Q=\" table:protection-key-digest-algorithm=\"http://www.w3.org/2000/09/xmldsig#sha256\"", "w\u00F6rd1"),
            ("the same by its other name", "table:protection-key=\"xkgrfbFo6AaObWwhSmpXRTglu03a6W045Mx4uCsAb5Q=\" table:protection-key-digest-algorithm=\"http://www.w3.org/2001/04/xmlenc#sha256\"", "w\u00F6rd1"),
            ("Excel's short one", Short, "1234"),
        })
        {
            var file = Protected(key);
            using (var book = Workbook.Open(file))
            {
                Is($"{name}: the sheet is protected", (true, "asked wrong done", false), (book.Sheets[0].IsProtected, Opened(book.Sheets[0].Unprotect, password), book.Sheets[0].IsProtected));
                Is($"{name}: taken away", "", Guarded(Saved(book), "table"));
                book.Sheets[0].Protect();
                Is($"{name}: put back without a password", "true", Guarded(Saved(book), "table"));
                Is($"{name}: which nobody asks for", (0, false), (Unasked(book.Sheets[0]), book.Sheets[0].IsProtected));
            }
            using (var book = Workbook.Open(file))
            {
                book.SetProperties(new DocumentProperties { Title = "New" });
                Is($"{name}: stays in a file changed elsewhere", Guarded(file, "table"), Guarded(Saved(book), "table"));
                var copy = book.CopySheet(book.Sheets[0]);
                Is($"{name}: a copy asks for it too", "asked wrong done", Opened(copy.Unprotect, password));
            }
        }
        static int Unasked(Worksheet sheet)
        {
            sheet.Unprotect();
            return 0;
        }

        // Excel's short hash goes from one kind of file to the other and back, also of a password longer than Excel takes.
        using (var book = Workbook.Open(Protected(Short)))
        {
            var workbook = book.ToArray(WorkbookFormat.OpenXml);
            Is("Excel's short hash in a workbook", "CC3D", Of(Part(workbook, "xl/worksheets/sheet1.xml").Descendants().First(e => e.Name.LocalName == "sheetProtection"), "password"));
            using var again = Workbook.Open(workbook);
            Is("and in a file made of that", Told, Guarded(again.ToOds(), "table"));
        }
        // The hash Excel writes since 2013 cannot be said, but the password itself can while it is known.
        using (var book = Workbook.Create("S"))
        {
            book.Sheets[0]["A1"] = 1;
            book.Sheets[0].Protect("w\u00F6rd1");
            var made = book.ToOds();
            Is("a password just given", "true xkgrfbFo6AaObWwhSmpXRTglu03a6W045Mx4uCsAb5Q= www.w3.org/2000/09/xmldsig#sha256", Guarded(made, "table"));
            using (var read = Workbook.Open(made))
                Is("asked for when the file is read again", "asked wrong done", Opened(read.Sheets[0].Unprotect, "w\u00F6rd1"));
            using var again = Workbook.Open(book.ToArray());
            var said = "saved";
            try
            {
                again.ToOds();
            }
            catch (InvalidOperationException e)
            {
                said = e.Message.Contains("Excel's hash", StringComparison.Ordinal) ? "refused" : e.Message;
            }
            Is("a password of which only that hash is known", "refused", said);
            again.Sheets[0].Unprotect("w\u00F6rd1");
            again.Sheets[0].Protect("w\u00F6rd1");
            Is("and given anew", Guarded(made, "table"), Guarded(again.ToOds(), "table"));
        }

        // The workbook's structure.
        foreach (var (key, asked) in new[] { ("", "done done done"), ($" table:protection-key=\"YKDnKBgAEnhtbHdzSDi3TbGpgls=\" table:protection-key-digest-algorithm=\"{Sha1}\"", "asked wrong done") })
        {
            var name = key.Length == 0 ? "a structure protected without a password" : "a structure protected with one";
            var file = Changed(Book(Row(Number(1))), "content.xml", ("<office:spreadsheet", $"<office:spreadsheet table:structure-protected=\"true\"{key}"));
            using var book = Workbook.Open(file);
            var refused = false;
            try
            {
                book.AddSheet("New");
            }
            catch (InvalidOperationException)
            {
                refused = true;
            }
            Is($"{name}: takes no sheet", (true, true), (book.IsProtected, refused));
            book.Sheets[0]["B2"] = 5;
            Is($"{name}: stays when a cell is changed", Guarded(file, "spreadsheet"), Guarded(Saved(book), "spreadsheet"));
            using (var workbook = Workbook.Open(book.ToArray(WorkbookFormat.OpenXml)))
                Is($"{name}: in a workbook, and in a file made of that, which Excel would not open with a password", (true, "true"), (workbook.IsProtected, Guarded(workbook.ToOds(), "spreadsheet")));
            Is($"{name}: taken away", (asked, false, ""), (Opened(book.Unprotect, "w\u00F6rd1"), book.IsProtected, Guarded(Saved(book), "spreadsheet")));
        }
    }
}
