using FreeSlate.Vba;
using FreeSlate.Xlsx.Vba;

namespace FreeSlate.Xlsx;

// What macros print: the program around them does it, after BeforePrint.
public sealed partial class ExcelApplication
{
    string? printer;

    /// <summary>
    /// Application.ActivePrinter: the printer macros print on, with the words Windows gives it a port by ("Name on Ne01:"). A macro may name another, which <see cref="IExcelHost.Print"/> is told; at first it is one every Windows has.
    /// </summary>
    public string Printer
    {
        get => printer ?? (Culture.Language.Name == "de" ? "Microsoft Print to PDF auf Ne01:" : "Microsoft Print to PDF on Ne01:");
        set
        {
            printer = value;
            Host.SettingChanged(this, "ActivePrinter");
        }
    }

    /// <summary>
    /// Raises BeforePrint of a workbook: a program calls it before it prints for its user.
    /// </summary>
    /// <returns>False where a macro refused the print.</returns>
    public async ValueTask<bool> PrintingAsync(Workbook book)
    {
        Find(book);
        return !await RefusedAsync(book, "BeforePrint", "WorkbookBeforePrint");
    }

    /// <summary>PrintOut of a workbook, of sheets, of a window, of cells: From, To, Copies, Preview, ActivePrinter, PrintToFile, Collate, PrToFileName, IgnorePrintAreas.</summary>
    /// <param name="sheets">The sheets.</param>
    /// <param name="a">The arguments.</param>
    /// <param name="range">The cells, where only some are printed.</param>
    internal async ValueTask<VbaValue> PrintAsync(IReadOnlyList<Worksheet> sheets, VbaArguments a, RangeRef? range = null)
    {
        var book = sheets[0].Workbook;
        if (!await PrintingAsync(book))
            return false;
        Settle(book);
        var file = a.Text(7) is { Length: > 0 } name ? PathOf(a, name) : a.Flag(5, false) ? "" : null;
        var job = new ExcelPrintJob(book, sheets)
        {
            Range = range, First = a.Has(0) ? a[0].ToInt32() : null, Last = a.Has(1) ? a[1].ToInt32() : null, Copies = Math.Max(1, a.Whole(2, 1)), IsPreview = a.Flag(3, false), Printer = a.Text(4) ?? printer,
            FileName = file, Collates = a.Flag(6, true), IgnorePrintAreas = a.Count > 8 && a.Flag(8, false),
        };
        return await Host.Print(job) ? true : throw ExcelErrors.Failed("PrintOut method failed: the program does not print for macros.");
    }

    /// <summary>PrintPreview of a workbook, of sheets, of a window, of cells.</summary>
    internal async ValueTask<VbaValue> PreviewAsync(IReadOnlyList<Worksheet> sheets, RangeRef? range = null)
    {
        var book = sheets[0].Workbook;
        if (!await PrintingAsync(book))
            return false;
        Settle(book);
        return await Host.Print(new ExcelPrintJob(book, sheets) { Range = range, IsPreview = true }) ? true : throw ExcelErrors.Failed("PrintPreview method failed: the program shows no preview for macros.");
    }

    /// <summary>ExportAsFixedFormat of a workbook, of sheets, of cells: Type, Filename, Quality, IncludeDocProperties, IgnorePrintAreas, From, To, OpenAfterPublish.</summary>
    internal async ValueTask ExportAsync(IReadOnlyList<Worksheet> sheets, VbaArguments a, RangeRef? range = null)
    {
        var book = sheets[0].Workbook;
        // 0 is a PDF; an XPS is made by nobody here.
        if (a[0].ToInt32() != 0)
            throw ExcelErrors.NotDone("ExportAsFixedFormat makes PDF files only");
        if (!await PrintingAsync(book))
            return;
        Settle(book);
        var name = a.Text(1) ?? NameOf(book);
        if (EndingOf(name) is not ".pdf")
            name = (EndingOf(name) is ".xlsx" or ".xlsm" or ".xlsb" or ".xls" or ".csv" ? name[..name.LastIndexOf('.')] : name) + ".pdf";
        var job = new ExcelPrintJob(book, sheets) { Range = range, First = a.Has(5) ? a[5].ToInt32() : null, Last = a.Has(6) ? a[6].ToInt32() : null, FileName = PathOf(a, name), IgnorePrintAreas = a.Flag(4, false) };
        if (await Host.MakePdf(job) is not { } bytes)
            throw ExcelErrors.Failed("ExportAsFixedFormat method failed: the program makes no PDF files for macros.");
        try
        {
            Write(FilesNeeded(), job.FileName, bytes);
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException)
        {
            throw ExcelErrors.Failed($"The file {job.FileName} cannot be written.");
        }
    }
}
