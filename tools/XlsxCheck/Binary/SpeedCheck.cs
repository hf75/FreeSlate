using System.Diagnostics;
using FreeSlate;
using FreeSlate.Xlsx;

namespace XlsxCheck.Binary;

/// <summary>How long a large sheet takes to be written and read in both formats: numbers, texts, dates and formulas side by side.</summary>
static class SpeedCheck
{
    public static int Run(int cells)
    {
        const int width = 20;
        using var book = Workbook.Create();
        var sheet = book.Sheets[0];
        var random = new Random(1);
        var time = Stopwatch.StartNew();
        for (var r = 0; r < cells / width; r++)
        {
            for (var c = 0; c < width; c++)
            {
                if (c < 8)
                    sheet.SetValue(r, c, random.Next(0, 100000));
                else if (c < 12)
                    sheet.SetValue(r, c, random.NextDouble() * 1000);
                else if (c < 16)
                    sheet.SetValue(r, c, c < 14 ? "Item " + random.Next(0, 2000) : "Row " + r + " of " + c);
                else
                    sheet.SetFormula(r, c, c == 16 ? $"SUM(A{r + 1}:H{r + 1})" : c == 17 ? $"IF(I{r + 1}>500,J{r + 1}*2,K{r + 1}-1)" : c == 18 ? $"M{r + 1}&\" x\"" : $"ROUND(L{r + 1}/3,2)+$A$1");
            }
        }
        Console.WriteLine($"{cells} cells made in {time.Elapsed.TotalSeconds:0.0} s");
        time.Restart();
        book.Calculate();
        Console.WriteLine($"calculated in {time.Elapsed.TotalSeconds:0.0} s");
        foreach (var format in new[] { WorkbookFormat.Binary, WorkbookFormat.OpenXml, WorkbookFormat.Binary, WorkbookFormat.OpenXml })
        {
            GC.Collect();
            var before = GC.GetTotalAllocatedBytes();
            time.Restart();
            var bytes = book.ToArray(format);
            var (wrote, used) = (time.Elapsed.TotalSeconds, GC.GetTotalAllocatedBytes() - before);
            before = GC.GetTotalAllocatedBytes();
            time.Restart();
            using var again = Workbook.Open(bytes);
            foreach (var s in again.Sheets)
                s.Load();
            Console.WriteLine($"{format}: {bytes.Length / 1e6:0.0} MB; written in {wrote:0.00} s ({used / 1e6:0} MB used), read in {time.Elapsed.TotalSeconds:0.00} s ({(GC.GetTotalAllocatedBytes() - before) / 1e6:0} MB used)");
        }
        return 0;
    }
}
