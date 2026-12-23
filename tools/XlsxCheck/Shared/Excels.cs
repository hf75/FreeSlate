using System.Runtime.InteropServices;
using System.Runtime.Versioning;
using System.Text;
using XlsxCheck.Excel;

namespace XlsxCheck.Shared;

/// <summary>An Excel for the questions about shared workbooks, and another one where that one ends over a question, as it does now and then.</summary>
/// <param name="folder">Where the workbooks lie it is asked about.</param>
[SupportedOSPlatform("windows")]
sealed class Excels(string folder) : IDisposable
{
    ExcelSession? excel;

    /// <summary>The version of the Excel that was asked last.</summary>
    public string Version { get; private set; } = "";

    public T Ask<T>(Func<ExcelSession, T> question)
    {
        for (var tries = 1; ; tries++)
        {
            var session = excel ??= new ExcelSession { StepLimit = TimeSpan.FromMinutes(2) };
            Version = session.Version;
            try { return session.Step(() => question(session)); }
            catch (Exception e) when (HistoryExcel.IsGone(e) && !session.Broken && tries < 3) { excel = null; }
        }
    }

    /// <summary>Goes on after a question that failed: with the same Excel where its workbooks can be closed, else with another.</summary>
    public void Clear()
    {
        try
        {
            for (var i = excel is { Broken: false } ? (int)excel.Application.Workbooks.Count : 0; i >= 1; i--)
            {
                dynamic book = excel!.Application.Workbooks[i];
                if (((string)book.FullName).StartsWith(folder, StringComparison.OrdinalIgnoreCase))
                    book.Close(SaveChanges: false);
            }
            if (excel is { Broken: true })
                excel = null;
        }
        catch (COMException) { excel = null; }
    }

    public void Dispose() => excel?.Dispose();

    /// <summary>
    /// Whether Excel can be asked for a workbook's history. It lays out the sheet it makes for the printer Windows takes where none is named;
    /// one that does not answer, as a network printer that is switched off, keeps it waiting for minutes, with a window before the user.
    /// </summary>
    public bool Lists { get; } = Answers();

    static bool Answers()
    {
        var answer = Task.Run(() =>
        {
            var name = new StringBuilder(300);
            var length = name.Capacity;
            if (!GetDefaultPrinter(name, ref length))
                return false;
            var context = CreateIC("WINSPOOL", name.ToString(), null, IntPtr.Zero);
            return context != IntPtr.Zero && DeleteDC(context);
        });
        return answer.Wait(TimeSpan.FromSeconds(3)) && answer.Result;
    }

    [DllImport("winspool.drv", EntryPoint = "GetDefaultPrinterW", CharSet = CharSet.Unicode)]
    static extern bool GetDefaultPrinter(StringBuilder name, ref int length);

    [DllImport("gdi32.dll", EntryPoint = "CreateICW", CharSet = CharSet.Unicode)]
    static extern IntPtr CreateIC(string driver, string printer, string? port, IntPtr settings);

    [DllImport("gdi32.dll")]
    static extern bool DeleteDC(IntPtr context);
}
