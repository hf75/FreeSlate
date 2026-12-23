using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using FreeSlate;
using XlsxCheck.Excel;

namespace XlsxCheck.Shared;

/// <summary>What Excel makes of workbooks the engine shared, protected, or shares no longer: `XlsxCheck history-truth --engine` asks it, and holds what it says against what it says of its own.</summary>
[SupportedOSPlatform("windows")]
static class SharingTruth
{
    static byte[] Made(Action<Workbook> work, string user = "Ann")
    {
        using var book = Workbook.Create("Data", "More");
        book.UserName = user;
        book.FileName = "Shared.xlsx";
        book.Clock = () => HistoryBlock.Time(0);
        for (var i = 0; i < 12; i++)
            book.Sheets[0].SetValue(i, 0, i + 1);
        work(book);
        return book.ToArray();
    }

    /// <summary>The workbooks, what is done with each in Excel, and what it says to that.</summary>
    public static readonly (string Name, Func<byte[]> Make, string Asked, string Said)[] Cases =
    [
        ("shared", () => Made(b => b.Share()), "shared; set A1 5; save; list", "shared; done; done; 1 Data A1 5 1"),
        ("shared by nobody", () => Made(b => b.Share(), ""), "shared; set A1 5; save; list", "shared; done; done; 1 Data A1 5 1"),
        ("shared, changed and saved again", () => Made(b => { b.Share(); b.Sheets[0].SetValue(0, 0, 7); b.ToArray(); b.Sheets[0].InsertRows(3); }), "shared; set A2 5; save; list", "shared; done; done; 1 Data A1 7 1, 2 Data 4:4  , 3 Data A2 5 2"),
        ("shared, rejected", () => Made(b => { b.Share(); b.Sheets[0].SetValue(0, 0, 7); b.Sheets[0].InsertRows(3); b.RejectChanges(); }), "shared; list; reject; set A2 5; save; list", "shared; 1 Data 4:4  , 2 Data A1 7 1, 3 Data 4:4  , 4 Data A1 1 ; done; done; done; 1 Data 4:4  , 2 Data A1 7 1, 3 Data 4:4  , 4 Data A1 1 , 5 Data A2 5 2"),
        ("shared, accepted", () => Made(b => { b.Share(); b.Sheets[0].SetValue(0, 0, 7); b.AcceptChanges(); }), "shared; reject; get A1", "shared; done; 7"),
        ("protected", () => Made(b => { b.Share(); b.ProtectSharing(); }), "shared; alone; unprotect; alone", "shared; refused; done; done"),
        ("protected with a password", () => Made(b => b.ProtectSharing("word")), "shared; alone; unprotect other; alone; unprotect word; alone", "shared; refused; refused; refused; done; done"),
        ("protected no longer", () => Made(b => { b.ProtectSharing("word"); b.UnprotectSharing("word"); }), "shared; alone", "shared; done"),
        ("shared no longer", () => Made(b => { b.Share(); b.Sheets[0].SetValue(0, 0, 7); b.ToArray(); b.StopSharing(); }), "alone; merge A1:B2; save", "done; done; done"),
        ("not shared", () => Made(b => { }), "accept; reject; unprotect", "refused; refused; done"),
    ];

    /// <summary>What Excel says to a workbook: a word for each thing asked of it.</summary>
    public static string Ask(ExcelSession excel, string folder, byte[] file, string asked)
    {
        var path = Path.Combine(folder, "Shared.xlsx");
        File.WriteAllBytes(path, file);
        dynamic book = excel.Application.Workbooks.Open(Filename: path, UpdateLinks: 0, ReadOnly: false, IgnoreReadOnlyRecommended: true, Notify: false, AddToMru: false);
        try
        {
            excel.WaitReady();
            var said = new List<string>();
            if (Excel.Edits.Repaired(book) is string caption)
                said.Add("repaired " + caption);
            foreach (var step in asked.Split("; "))
            {
                var words = step.Split(' ');
                try { said.Add(Do(book, words)); }
                catch (Exception e) when (e is COMException or System.Reflection.TargetInvocationException or ArgumentException && !ExcelSession.IsBusy(e)) { said.Add("refused"); }
            }
            return string.Join("; ", said);
        }
        finally { ExcelSession.Close(book); }
    }

    static string Do(dynamic book, string[] words)
    {
        dynamic sheet = book.Worksheets["Data"];
        switch (words[0])
        {
            case "shared":
                return (bool)book.MultiUserEditing ? "shared" : "not shared";
            case "set":
                sheet.Range[words[1]].Value2 = double.Parse(words[2], System.Globalization.CultureInfo.InvariantCulture);
                break;
            case "get":
                return Convert.ToString((object)sheet.Range[words[1]].Value2, System.Globalization.CultureInfo.InvariantCulture)!;
            case "merge":
                sheet.Range[words[1]].Merge();
                break;
            case "save":
                book.Save();
                break;
            case "accept":
                book.AcceptAllChanges();
                break;
            case "reject":
                book.RejectAllChanges();
                break;
            // Only where it is shared: Excel saves the workbook then, which is what stopping means.
            case "alone":
                if ((bool)book.MultiUserEditing)
                    book.ExclusiveAccess();
                if ((bool)book.MultiUserEditing)
                    return "refused";
                break;
            case "unprotect":
                book.UnprotectSharing(words.Length > 1 ? words[1] : Type.Missing);
                break;
            case "list":
            {
                book.HighlightChangesOptions(2, Type.Missing, Type.Missing);
                book.ListChangesOnNewSheet = true;
                object[,] values = book.Worksheets[book.Worksheets.Count].UsedRange.Value2 as object[,] ?? throw new InvalidOperationException("Excel made no list.");
                var lines = new List<string>();
                for (var r = 2; r <= values.GetLength(0) - 2; r++)
                    lines.Add(string.Join(" ", new[] { 1, 6, 7, 8, 9 }.Select(c => Convert.ToString(values[r, c], System.Globalization.CultureInfo.InvariantCulture)!.TrimStart('\''))));
                book.ListChangesOnNewSheet = false;
                return string.Join(", ", lines);
            }
        }
        return "done";
    }
}
